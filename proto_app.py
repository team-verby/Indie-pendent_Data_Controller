from __future__ import annotations

import re
import sys
import random
from pathlib import Path
from datetime import datetime, time, timedelta, date

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from PySide6.QtGui import QStandardItemModel, QStandardItem, QKeySequence, QBrush, QColor, QFont
from PySide6.QtCore import Qt, QModelIndex, Signal, QAbstractProxyModel, QObject, QEvent, QTimer, QThread
from PySide6.QtSql import QSqlQuery, QSqlTableModel
from PySide6.QtWidgets import (
    QWidget,
    QApplication,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QFileDialog,
    QProgressBar,
    QAbstractItemView,    QComboBox,
    QStyledItemDelegate,
    QTableView,
    QHeaderView,
    QLabel,
    QDialog,
    QDialogButtonBox,
    QLineEdit,
    QPlainTextEdit,
    QVBoxLayout,
    QInputDialog
)

from ui.proto import Ui_MainWindow
from db import open_db, init_schema, parse_promo_period_text, purge_expired_campaigns, checkpoint_and_close_db, _app_db_path
from customer_report_pdf import make_playlist_pdf, pdf_to_png

_TIME_LABEL_RE = re.compile(r"^\s*(\d{1,2}):(\d{2})\s*~\s*(\d{1,2}):(\d{2})\s*$")
_YT_MUSIC_API_CHUNK_SIZE = 200

class _YtMusicSavePlaylistWorker(QObject):
    """YTMusic에 신규 플레이리스트를 생성하고 곡을 추가한다. (UI 스레드 블로킹 방지용)"""

    progress = Signal(int, int, str)  # current, total, message
    log = Signal(str)
    finished = Signal(str, int, int, int, int)  # title, added, missing_count, found_count, final_chunk_size
    failed = Signal(str)

    def __init__(self, yt, playlist_title: str, desc: str, pairs: list[tuple[str, str]], chunk_size: int):
        super().__init__()
        self._yt = yt
        self._playlist_title = playlist_title
        self._desc = desc
        self._pairs = pairs
        self._chunk_size = chunk_size if chunk_size > 0 else _YT_MUSIC_API_CHUNK_SIZE

    def _extract_playlist_id(self, payload) -> str:
        pid_val = None

        if isinstance(payload, str):
            pid_val = payload
        elif isinstance(payload, dict):
            pid_val = payload.get("playlistId") or payload.get("id")
            if not pid_val:
                browse_id = payload.get("browseId")
                if isinstance(browse_id, str) and browse_id.startswith("VL"):
                    pid_val = browse_id[2:]
        else:
            pid_val = payload

        pid_s = (str(pid_val).strip() if pid_val is not None else "")
        if not pid_s:
            raise RuntimeError(f"Unexpected playlist payload: {payload}")
        return pid_s

    def _find_playlist_id_by_exact_title(self, title: str) -> str | None:
        title_s = (title or "").strip()
        if not title_s:
            return None

        try:
            playlists = self._yt.get_library_playlists(limit=None)
        except Exception as e:
            raise RuntimeError(f"라이브러리 플레이리스트 조회 실패: {e}")

        matches: list[str] = []
        for pl in (playlists or []):
            if not isinstance(pl, dict):
                continue
            if (str(pl.get("title") or "").strip()) != title_s:
                continue
            try:
                matches.append(self._extract_playlist_id(pl))
            except Exception:
                continue

        uniq: list[str] = []
        seen: set[str] = set()
        for pid in matches:
            if pid in seen:
                continue
            seen.add(pid)
            uniq.append(pid)

        if not uniq:
            return None
        if len(uniq) > 1:
            raise RuntimeError(
                f"같은 이름의 플레이리스트가 여러 개 있습니다: '{title_s}' ({len(uniq)}개). "
                "중복 플레이리스트를 정리한 후 다시 시도하세요."
            )
        return uniq[0]

    def _clear_playlist_items(self, playlist_id: str, *, chunk_size: int) -> int:
        playlist = self._yt.get_playlist(playlist_id, limit=None)
        tracks = playlist.get("tracks", []) or []
        if not isinstance(tracks, list) or not tracks:
            return 0

        removed = 0
        for i in range(0, len(tracks), chunk_size):
            batch = tracks[i : i + chunk_size]
            self._yt.remove_playlist_items(playlist_id, batch)
            removed += len(batch)
        return removed

    def run(self) -> None:
        try:
            playlist_id_raw = self._yt.create_playlist(self._playlist_title, self._desc)
            if isinstance(playlist_id_raw, str):
                playlist_id = playlist_id_raw
            elif isinstance(playlist_id_raw, dict):
                pid_val = playlist_id_raw.get("playlistId") or playlist_id_raw.get("id")
                if not pid_val:
                    raise RuntimeError(f"Unexpected create_playlist response: {playlist_id_raw}")
                playlist_id = str(pid_val)
            else:
                playlist_id = str(playlist_id_raw)
        except Exception as e:
            self.failed.emit(f"플레이리스트 생성 실패: {e}")
            return

        # (title, artist) -> videoId 매핑
        total_pairs = len(self._pairs)
        video_ids: list[str] = []
        missing: list[str] = []

        for idx, (title, artist) in enumerate(self._pairs, start=1):
            title_s = (title or "").strip()
            artist_s = (artist or "").strip()
            query = (f"{title_s} {artist_s}").strip()

            vid: str | None = None
            if query:
                try:
                    # filter='songs' 우선
                    results = self._yt.search(query, filter="songs", limit=3)  # type: ignore[call-arg]
                    if isinstance(results, list):
                        for r in results:
                            if isinstance(r, dict) and r.get("videoId"):
                                vid = str(r.get("videoId"))
                                break
                except Exception:
                    vid = None

            if vid:
                video_ids.append(vid)
            else:
                if title_s or artist_s:
                    missing.append(f"{artist_s} - {title_s}" if artist_s else title_s)

            # 검색 진행률
            self.progress.emit(idx, max(total_pairs, 1), f"[YTMusic] 검색 {idx}/{max(total_pairs, 1)}")

        found_count = len(video_ids)
        if not video_ids:
            # 플레이리스트는 생성되었으나 곡을 찾지 못한 경우
            self.finished.emit(self._playlist_title, 0, len(missing), 0, int(self._chunk_size))
            return

        # 요청은 길이가 길면 실패할 수 있어 청크로 나눔
        chunk_size = int(self._chunk_size) if int(self._chunk_size) > 0 else _YT_MUSIC_API_CHUNK_SIZE
        added = 0
        i = 0

        # 전체 진행률: 검색(total_pairs) + 추가(total_chunks)
        total_chunks = (len(video_ids) + chunk_size - 1) // chunk_size
        chunk_idx = 0
        while i < len(video_ids):
            chunk = video_ids[i : i + chunk_size]
            try:
                # ytmusicapi 버전에 따라 중복 허용 옵션이 있을 수 있음
                try:
                    self._yt.add_playlist_items(playlist_id, chunk, duplicates=True)  # type: ignore[call-arg]
                except TypeError:
                    self._yt.add_playlist_items(playlist_id, chunk)
                added += len(chunk)
                i += len(chunk)
                chunk_idx += 1
                self.progress.emit(
                    total_pairs + chunk_idx,
                    total_pairs + max(total_chunks, 1),
                    f"[YTMusic] 추가 {chunk_idx}/{max(total_chunks, 1)}",
                )
            except Exception as e:
                # 후속 오류 방지를 위해 청크를 200으로 낮춰 재시도(1회)
                if chunk_size > 200:
                    self.log.emit(f"[WARN] add_playlist_items failed; reduce chunk_size {chunk_size} -> 200: {e}")
                    chunk_size = 200
                    self._chunk_size = 200
                    total_chunks = (len(video_ids) + chunk_size - 1) // chunk_size
                    continue
                self.failed.emit(f"곡 추가 실패: {e}")
                return

        self.finished.emit(self._playlist_title, int(added), len(missing), int(found_count), int(self._chunk_size))


def parse_time_label(label: str) -> tuple[str, int, int, int, int]:
    """'HH:MM~HH:MM' -> (normalized_label, start_min, end_min, duration_min, expected_song_count)

    - 자정 넘김(end < start)은 허용: duration = (1440-start)+end
    - expected_song_count = duration_min * 18 / 60 (정수여야 함)
    """
    m = _TIME_LABEL_RE.match(label or "")
    if not m:
        raise ValueError("시간 형식은 'HH:MM~HH:MM' 이어야 합니다. (예: 21:30~23:00)")

    sh, sm, eh, em = map(int, m.groups())
    if not (0 <= sh <= 23 and 0 <= eh <= 23 and 0 <= sm <= 59 and 0 <= em <= 59):
        raise ValueError("시간 값이 유효 범위를 벗어났습니다. (시: 0~23, 분: 0~59)")

    start_min = sh * 60 + sm
    end_min = eh * 60 + em

    if start_min == end_min:
        raise ValueError("시작/끝 시간이 동일합니다. (duration=0)")

    if end_min > start_min:
        duration_min = end_min - start_min
    else:
        # 자정 넘김
        duration_min = (1440 - start_min) + end_min

    # 1시간 = 18곡 => 10분 = 3곡 단위로 떨어지는 편이 자연스러움
    # (정책이 바뀌면 여기만 수정하면 됨)
    numerator = duration_min * 18
    if numerator % 60 != 0:
        raise ValueError("블록 길이로부터 곡 개수를 정수로 계산할 수 없습니다. (권장: 10분 단위)")
    expected_song_count = numerator // 60
    if expected_song_count < 1:
        raise ValueError("블록 길이가 너무 짧아 곡 개수가 1 미만입니다.")

    normalized = f"{sh:02d}:{sm:02d}~{eh:02d}:{em:02d}"
    return normalized, start_min, end_min, duration_min, expected_song_count


class TSVCopyPasteFilter(QObject):
    """QTableView에 Ctrl+C / Ctrl+V (Clipboard TSV) copy/paste를 제공하기 위한 eventFilter."""

    def __init__(self, table, paste_handler, copy_handler=None):
        super().__init__(table)
        self._table = table
        self._paste_handler = paste_handler
        self._copy_handler = copy_handler

    def eventFilter(self, obj, event):
        if obj is self._table and event.type() == QEvent.Type.KeyPress:
            if event.matches(QKeySequence.StandardKey.Paste):
                self._paste_handler()
                return True
            if self._copy_handler is not None and event.matches(QKeySequence.StandardKey.Copy):
                self._copy_handler()
                return True
        return super().eventFilter(obj, event)



class PutTableRowAddFilter(QObject):
    """AIPlaylistPutTable의 행을 '스프레드시트처럼' 쉽게 추가하기 위한 필터.

    - 테이블의 빈 영역(행이 없는 공간) 클릭: 마지막 행이 비어있으면 그 행으로 이동, 아니면 새 행 추가
    - 마지막 셀에서 Enter: 새 행 추가
    """

    def __init__(self, table, add_row_fn):
        super().__init__(table)
        self._table = table
        self._add_row_fn = add_row_fn

    def eventFilter(self, obj, event):
        # 빈 영역 클릭 -> 행 추가(또는 마지막 빈 행으로 이동)
        if obj is self._table.viewport() and event.type() == QEvent.Type.MouseButtonPress:
            if event.button() == Qt.MouseButton.LeftButton:
                idx = self._table.indexAt(event.position().toPoint())
                if not idx.isValid():
                    self._add_row_fn(force_new=False)
                    return True

        # 마지막 셀에서 Enter -> 새 행 추가
        if obj is self._table and event.type() == QEvent.Type.KeyPress:
            if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and event.modifiers() == Qt.KeyboardModifier.NoModifier:
                idx = self._table.currentIndex()
                m = self._table.model()
                if idx.isValid() and m is not None:
                    if idx.row() == m.rowCount() - 1 and idx.column() == m.columnCount() - 1:
                        QTimer.singleShot(0, lambda: self._add_row_fn(force_new=True))
                        return False

        return super().eventFilter(obj, event)



class PutTableDeleteClearFilter(QObject):
    """AIPlaylistPutTable에서 Delete/Backspace로 선택된 셀 내용을 비우기 위한 필터.

    - 스프레드시트처럼 Delete/Backspace는 '셀 내용 비우기'로 동작한다.
    - 편집 중(editor focus)에는 보통 editor가 키를 소비하므로, 이 필터는 테이블 포커스 상태에서만 동작한다.
    """

    def __init__(self, table, clear_fn):
        super().__init__(table)
        self._table = table
        self._clear_fn = clear_fn

    def eventFilter(self, obj, event):
        if obj is self._table and event.type() == QEvent.Type.KeyPress:
            if event.modifiers() == Qt.KeyboardModifier.NoModifier and event.key() in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace):
                self._clear_fn()
                return True
        return super().eventFilter(obj, event)


class AIPlaylistComboDelegate(QStyledItemDelegate):
    """3번째 열(AI 플리)을 콤보박스로 선택하게 하는 delegate."""

    def __init__(self, parent, items_provider, editable: bool = True):
        super().__init__(parent)
        self._items_provider = items_provider
        self._editable = editable

    def createEditor(self, parent, option, index):
        cb = QComboBox(parent)
        cb.setEditable(self._editable)
        cb.addItems(list(self._items_provider() or []))
        return cb

    def setEditorData(self, editor, index):
        val = index.data(Qt.ItemDataRole.EditRole)
        if val is None:
            val = index.data(Qt.ItemDataRole.DisplayRole)
        val = (val or "").strip()
        i = editor.findText(val)
        if i >= 0:
            editor.setCurrentIndex(i)
        else:
            editor.setCurrentText(val)

    def setModelData(self, editor, model, index):
        model.setData(index, (editor.currentText() or "").strip(), Qt.ItemDataRole.EditRole)


class StoreSelectionProxyModel(QAbstractProxyModel):
    """stores(QSqlTableModel) 위에 가상 컬럼을 추가하는 Proxy.

    - column 0: 체크박스(메모리 기반, store_id 기준)
    - column 1..: 원본 stores 모델의 0.. 컬럼을 그대로 노출
    - (추가) 마지막 2개 컬럼(읽기 전용):
        - 총 곡수(int): 해당 매장의 current_playlist_items 행 수
        - 총 길이(분)(float): tracks.length_sec(또는 length_text 파싱) 합 / 60.0
    """

    checkedCountChanged = Signal(int)

    def __init__(self, source_model: QSqlTableModel, store_id_col: int, parent=None):
        super().__init__(parent)
        self.setSourceModel(source_model)
        self._sql_model: QSqlTableModel = source_model
        self._store_id_col = int(store_id_col) if store_id_col is not None else 0
        self._checked_ids: set[int] = set()

        # 매장별 플레이리스트 통계 캐시: store_id -> (count, total_sec)
        self._playlist_stats_cache: dict[int, tuple[int, int]] = {}

        # 원본 모델이 갱신되면 체크 카운트/버튼 상태 갱신
        source_model.modelReset.connect(self._emit_checked_count)
        source_model.rowsInserted.connect(self._emit_checked_count)
        source_model.rowsRemoved.connect(self._emit_checked_count)
        source_model.dataChanged.connect(self._emit_checked_count)

        # --- (FIX) SourceModel의 구조 변경 신호를 Proxy가 View에 전달해야 QTableView가 갱신됨 ---
        source_model.modelAboutToBeReset.connect(self.beginResetModel)
        source_model.modelReset.connect(self.endResetModel)

        source_model.rowsAboutToBeInserted.connect(self._src_rows_about_to_be_inserted)
        source_model.rowsInserted.connect(self._src_rows_inserted)
        source_model.rowsAboutToBeRemoved.connect(self._src_rows_about_to_be_removed)
        source_model.rowsRemoved.connect(self._src_rows_removed)

        source_model.layoutAboutToBeChanged.connect(self._src_layout_about_to_be_changed)
        source_model.layoutChanged.connect(self._src_layout_changed)

        source_model.dataChanged.connect(self._src_data_changed)

        # 원본이 바뀌면(매장 추가/삭제/리로드) 통계 캐시도 무효화
        source_model.modelReset.connect(self.invalidate_playlist_stats_cache)
        source_model.rowsInserted.connect(self.invalidate_playlist_stats_cache)
        source_model.rowsRemoved.connect(self.invalidate_playlist_stats_cache)
        
        

    def _src_rows_about_to_be_inserted(self, parent: QModelIndex, first: int, last: int):
        # 현재 proxy는 flat table 가정 (parent 무시)
        self.beginInsertRows(QModelIndex(), first, last)

    def _src_rows_inserted(self, parent: QModelIndex, first: int, last: int):
        self.endInsertRows()

    def _src_rows_about_to_be_removed(self, parent: QModelIndex, first: int, last: int):
        self.beginRemoveRows(QModelIndex(), first, last)

    def _src_rows_removed(self, parent: QModelIndex, first: int, last: int):
        self.endRemoveRows()

    def _src_layout_about_to_be_changed(self, *args):
        self.layoutAboutToBeChanged.emit(*args)

    def _src_layout_changed(self, *args):
        self.layoutChanged.emit(*args)

    def _src_data_changed(self, topLeft: QModelIndex, bottomRight: QModelIndex, roles=None):
        if roles is None:
            roles = []

        # 원본 col -> proxy col(+1)로 매핑해서 dataChanged 전달
        tl = self.mapFromSource(topLeft) if topLeft.isValid() else QModelIndex()
        br = self.mapFromSource(bottomRight) if bottomRight.isValid() else QModelIndex()
        if tl.isValid() and br.isValid():
            self.dataChanged.emit(tl, br, roles)

        # store_id 컬럼이 변하면(예: INSERT 후 id가 채워지는 시점) 체크박스(col 0)도 재평가 필요
        if topLeft.isValid() and bottomRight.isValid():
            if topLeft.column() <= self._store_id_col <= bottomRight.column():
                cb_tl = self.index(topLeft.row(), 0)
                cb_br = self.index(bottomRight.row(), 0)
                self.dataChanged.emit(cb_tl, cb_br, [Qt.ItemDataRole.CheckStateRole])

    def _source_col_count(self) -> int:
        try:
            return int(self.sourceModel().columnCount())
        except Exception:
            return 0

    def _col_song_count(self) -> int:
        # [0: 체크] + [1..source_col_count: 원본] 이후
        return self._source_col_count() + 1

    def _col_total_minutes(self) -> int:
        return self._source_col_count() + 2


    # ---- 기본 구조: 행 동일, 열은 +3 (0열이 체크박스, 마지막 2열은 Rdonly) ----
    def rowCount(self, parent=QModelIndex()):
        if parent.isValid():
            return 0
        return self.sourceModel().rowCount()

    def columnCount(self, parent=QModelIndex()):
        if parent.isValid():
            return 0
        return self.sourceModel().columnCount() + 3 # 체크박스 + 통계 2개

    def index(self, row, column, parent=QModelIndex()):
        if parent.isValid():
            return QModelIndex()
        return self.createIndex(row, column)

    def parent(self, child):
        return QModelIndex()

    def mapToSource(self, proxy_index: QModelIndex) -> QModelIndex:
        if not proxy_index.isValid():
            return QModelIndex()
        src_cols = self._source_col_count()
        col = int(proxy_index.column())
        if col == 0:
            return QModelIndex()  # 체크박스 열은 원본에 없음
        if 1 <= col <= src_cols:
            return self.sourceModel().index(proxy_index.row(), col - 1)
        # 통계 컬럼은 원본에 없음
        return QModelIndex()

    def mapFromSource(self, source_index: QModelIndex) -> QModelIndex:
        if not source_index.isValid():
            return QModelIndex()
        return self.createIndex(source_index.row(), source_index.column() + 1)

    def _store_id_at_row(self, row: int):
        src = self.sourceModel()
        idx = src.index(row, self._store_id_col)
        return src.data(idx)

    def _fetch_playlist_stats(self, store_id: int) -> tuple[int, int]:
        """DML로 store_id별 (총 곡수, 총 길이(초))를 계산."""
        db = self._sql_model.database()
        q = QSqlQuery(db)

        # tracks.length_sec가 없으면 length_text("m:ss")를 파싱하여 보조 사용
        length_sec_expr = (
            "COALESCE("
            "t.length_sec, "
            "CASE "
            "WHEN t.length_text LIKE '%:%' THEN "
            "(CAST(substr(t.length_text, 1, instr(t.length_text, ':')-1) AS INTEGER) * 60 + "
            " CAST(substr(t.length_text, instr(t.length_text, ':')+1) AS INTEGER)) "
            "ELSE 0 END, "
            "0)"
        )

        sql = (
            f"""
            SELECT
              COUNT(*) AS song_count,
              COALESCE(SUM({length_sec_expr}), 0) AS total_sec
            FROM current_playlist_items cpi
            JOIN time_blocks tb ON tb.block_id = cpi.block_id
            JOIN tracks t ON t.track_id = cpi.track_id
            WHERE tb.store_id = ?;
            """
        )

        if not q.prepare(sql):
            return (0, 0)
        q.addBindValue(int(store_id))
        if not q.exec():
            return (0, 0)
        if not q.next():
            return (0, 0)

        try:
            cnt = int(q.value(0)) if q.value(0) is not None else 0
        except Exception:
            cnt = 0
        try:
            total_sec = int(q.value(1)) if q.value(1) is not None else 0
        except Exception:
            total_sec = 0

        return (cnt, total_sec)

    def _playlist_stats_for_store(self, store_id: int) -> tuple[int, int]:
        if store_id in self._playlist_stats_cache:
            return self._playlist_stats_cache[store_id]
        v = self._fetch_playlist_stats(store_id)
        self._playlist_stats_cache[store_id] = v
        return v

    def invalidate_playlist_stats_cache(self, *args) -> None:
        """통계 캐시를 비우고(총 곡수/총 길이) 컬럼을 갱신한다."""
        self._playlist_stats_cache.clear()

        rc = self.rowCount()
        if rc <= 0:
            return

        first_extra = self._col_song_count()
        last_col = self.columnCount() - 1
        if last_col < first_extra:
            return

        tl = self.index(0, first_extra)
        br = self.index(rc - 1, last_col)
        self.dataChanged.emit(tl, br, [Qt.ItemDataRole.DisplayRole])

    # ---- 체크 상태 API ----
    def checked_store_ids(self) -> list[int]:
        """현재 체크된 store_id 목록(필터/정렬과 무관하게) 반환.

        - store_model(QSqlTableModel)이 필터를 적용해도, 체크 상태는 store_id 기반으로 유지한다.
        - DB에 더 이상 존재하지 않는 store_id는 자동으로 제외한다.
        """
        if not self._checked_ids:
            return []

        # DB에서 존재 여부를 확인(필터 영향 제거)
        db = self._sql_model.database()
        ids = sorted(self._checked_ids)
        placeholders = ",".join(["?"] * len(ids))
        q = QSqlQuery(db)
        q.prepare(f"SELECT store_id FROM stores WHERE store_id IN ({placeholders});")
        for sid in ids:
            q.addBindValue(int(sid))
        if not q.exec():
            # DB 오류가 있어도 UI 동작이 멈추지 않도록, 보수적으로 메모리 값 그대로 반환
            return ids

        exists: set[int] = set()
        while q.next():
            try:
                exists.add(int(q.value(0)))
            except Exception:
                pass

        # 존재하지 않는 id는 체크셋에서 제거
        self._checked_ids.intersection_update(exists)
        return sorted(self._checked_ids)

    def checked_count(self) -> int:
        return len(self.checked_store_ids())

    def check_all(self):
        self._checked_ids.clear()
        for r in range(self.sourceModel().rowCount()):
            sid = self._store_id_at_row(r)
            if sid is None:
                continue
            self._checked_ids.add(int(sid))
        self._emit_check_column_changed()
        self._emit_checked_count()

    def uncheck_all(self):
        self._checked_ids.clear()
        self._emit_check_column_changed()
        self._emit_checked_count()

    def _emit_check_column_changed(self):
        rc = self.rowCount()
        if rc <= 0:
            return
        tl = self.index(0, 0)
        br = self.index(rc - 1, 0)
        self.dataChanged.emit(tl, br, [Qt.ItemDataRole.CheckStateRole])

    def _emit_checked_count(self, *args):
        self.checkedCountChanged.emit(self.checked_count())

    # ---- View 데이터/편집 ----
    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):
        if role != Qt.ItemDataRole.DisplayRole:
            return None
        if orientation == Qt.Orientation.Horizontal:
            if section == 0:
                return "선택"
            if section == self._col_song_count():
                return "총 곡수"
            if section == self._col_total_minutes():
                return "총 길이(분)"
            return self.sourceModel().headerData(section - 1, orientation, role)
        return self.sourceModel().headerData(section, orientation, role)

    def flags(self, index: QModelIndex):
        if not index.isValid():
            return Qt.ItemFlag.NoItemFlags

        col = int(index.column())
        src_cols = self._source_col_count()

        if col == 0:
            return Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsUserCheckable

        if 1 <= col <= src_cols:
            src_idx = self.mapToSource(index)
            return self.sourceModel().flags(src_idx)
        # 통계 컬럼은 read-only
        return Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable

    def data(self, index: QModelIndex, role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None

        col = int(index.column())
        src_cols = self._source_col_count()

        if col == 0:
            if role == Qt.ItemDataRole.DisplayRole:
                return ""
            if role == Qt.ItemDataRole.CheckStateRole:
                sid = self._store_id_at_row(index.row())
                if sid is None:
                    return Qt.CheckState.Unchecked
                return Qt.CheckState.Checked if int(sid) in self._checked_ids else Qt.CheckState.Unchecked
            return None

        if 1 <= col <= src_cols:
            src_idx = self.mapToSource(index)
            return self.sourceModel().data(src_idx, role)

        # ---- 통계 컬럼 ----
        if role not in (Qt.ItemDataRole.DisplayRole, Qt.ItemDataRole.EditRole):
            return None

        sid = self._store_id_at_row(index.row())
        if sid is None:
            if col == self._col_song_count():
                return 0
            if col == self._col_total_minutes():
                return 0.0
            return None

        try:
            store_id = int(sid)
        except Exception:
            store_id = 0

        song_cnt, total_sec = self._playlist_stats_for_store(store_id)
        if col == self._col_song_count():
            return int(song_cnt)
        if col == self._col_total_minutes():
            try:
                return float(round(float(total_sec) / 60.0, 1))
            except Exception:
                return 0.0

        return None

    def setData(self, index: QModelIndex, value, role=Qt.ItemDataRole.EditRole):
        if not index.isValid():
            return False

        col = int(index.column())
        src_cols = self._source_col_count()

        if col == 0 and role == Qt.ItemDataRole.CheckStateRole:
            sid = self._store_id_at_row(index.row())
            if sid is None:
                return False
            sid_i = int(sid)
            if value == Qt.CheckState.Checked:
                self._checked_ids.add(sid_i)
            else:
                self._checked_ids.discard(sid_i)

            self.dataChanged.emit(index, index, [Qt.ItemDataRole.CheckStateRole])
            self._emit_checked_count()
            return True

        if 1 <= col <= src_cols:
            # 원본 위임(일반 편집)
            src_idx = self.mapToSource(index)
            return self.sourceModel().setData(src_idx, value, role)

        # 통계 컬럼은 수정 불가
        return False

    def sort(self, column: int, order=Qt.SortOrder.AscendingOrder):
        # 체크박스 열은 정렬 대상 제외
        if column == 0:
            return
        self.sourceModel().sort(column - 1, order)
        try:
            self._sql_model.select()
        except Exception:
            pass


class TimeBlocksModel(QSqlTableModel):
    """time_blocks 테이블을 '시간(label)' + 'mood' 중심으로 편집하기 위한 모델."""

    # time_blocks 컬럼 순서(스키마 기준)
    COL_BLOCK_ID = 0
    COL_STORE_ID = 1
    COL_LABEL = 2
    COL_START_MIN = 3
    COL_END_MIN = 4
    COL_DURATION_MIN = 5
    COL_EXPECTED_SONG_COUNT = 6
    COL_SORT_KEY = 7
    COL_MOOD = 8

    def __init__(self, parent, db):
        super().__init__(parent, db)
        self._current_store_id: int | None = None
        self.setTable("time_blocks")
        self.setEditStrategy(QSqlTableModel.EditStrategy.OnManualSubmit)

        # 헤더(표시되는 칼럼만 의미 있음)
        self.setHeaderData(self.COL_LABEL, Qt.Orientation.Horizontal, "시간")
        self.setHeaderData(self.COL_MOOD, Qt.Orientation.Horizontal, "무드")

    def set_store(self, store_id: int | None) -> None:
        self._current_store_id = int(store_id) if store_id is not None else None
        if self._current_store_id is None:
            self.setFilter("1=0")
        else:
            self.setFilter(f"store_id = {self._current_store_id}")
        self.setSort(self.COL_SORT_KEY, Qt.SortOrder.AscendingOrder)
        self.select()

    def flags(self, index):
        if not index.isValid():
            return super().flags(index)

        col = index.column()
        base = Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled

        # 사용자가 직접 편집해야 하는 칼럼은 2개만 노출
        if col in (self.COL_LABEL, self.COL_MOOD):
            return base | Qt.ItemFlag.ItemIsEditable

        # store_id는 UI에서 숨기지만, 새 행 추가 시 내부적으로 채워야 하므로 editable 허용(뷰에서 숨김)
        if col in (
            self.COL_STORE_ID,
            self.COL_START_MIN,
            self.COL_END_MIN,
            self.COL_DURATION_MIN,
            self.COL_EXPECTED_SONG_COUNT,
            self.COL_SORT_KEY,
        ):
            return base | Qt.ItemFlag.ItemIsEditable

        return base
    
    def normalize_time_label_row(self, row: int, label: str) -> bool:
        """label을 파싱하여 normalized label 및 파생 컬럼(start/end/duration/expected/sort_key)을 갱신한다.

        - 무드/시간대 구성 탭에서 입력 중에는 label을 건드리지 않고,
          저장 시점(save)에서만 일괄 정규화/검증하기 위해 분리.
        """
        normalized, start_min, end_min, duration_min, expected_song_count = parse_time_label(str(label))
        role = Qt.ItemDataRole.EditRole

        ok = True
        ok = ok and super().setData(self.index(row, self.COL_LABEL), normalized, role)
        ok = ok and super().setData(self.index(row, self.COL_START_MIN), start_min, role)
        ok = ok and super().setData(self.index(row, self.COL_END_MIN), end_min, role)
        ok = ok and super().setData(self.index(row, self.COL_DURATION_MIN), duration_min, role)
        ok = ok and super().setData(self.index(row, self.COL_EXPECTED_SONG_COUNT), expected_song_count, role)
        ok = ok and super().setData(self.index(row, self.COL_SORT_KEY), start_min, role)
        return ok

    def setData(self, index, value, role=Qt.ItemDataRole.EditRole):
        if role != Qt.ItemDataRole.EditRole or not index.isValid():
            return super().setData(index, value, role)

        col = index.column()

        if col == self.COL_LABEL:
            # 입력 중에는 label 파싱/정규화를 하지 않는다(저장 시점에서 일괄 처리).
            v = (str(value).strip() if value is not None else "")
            return super().setData(index, v, role)


        if col == self.COL_MOOD:
            # 빈 문자열은 NULL로 처리
            v = (str(value).strip() if value is not None else "")
            return super().setData(index, v if v else None, role)

        return super().setData(index, value, role)


class ReadOnlySqlTableModel(QSqlTableModel):
    """QSqlTableModel read-only wrapper (UI에서 직접 수정 방지)."""

    def flags(self, index):
        f = super().flags(index)
        return f & ~Qt.ItemFlag.ItemIsEditable



class CustomerPlaylistModel(QStandardItemModel):
    """매장별 플레이리스트 표시/편집용 모델.

    UI는 스프레드시트 표현(시간은 블록 첫 행만 표시)을 유지하되,
    각 행을 (block_id, position)으로 매핑하여 DB 커밋을 가능하게 한다.
    """

    ROLE_BLOCK_ID = int(Qt.ItemDataRole.UserRole) + 101
    ROLE_POSITION = int(Qt.ItemDataRole.UserRole) + 102

    def flags(self, index: QModelIndex):
        if not index.isValid():
            return super().flags(index)

        f = super().flags(index)

        # 시간 컬럼(0)은 time_blocks에서 파생되는 값이므로 편집 비활성
        if index.column() == 0:
            return f & ~Qt.ItemFlag.ItemIsEditable

        return f | Qt.ItemFlag.ItemIsEditable


class SongDataTableModel(QStandardItemModel):
    """SongData 탭 편집용 모델.

    - 일반 플레이리스트 뷰: [인덱스, 제목, 가수, 시간, vlink]
    - vlink NULL 전용 뷰: [인덱스, 데이터 플레이리스트, 제목, 가수, 시간, vlink]
    - 각 행은 item_id / songdata_playlist_id 메타데이터를 함께 가진다.
    """

    ROLE_ITEM_ID = int(Qt.ItemDataRole.UserRole) + 201
    ROLE_PLAYLIST_ID = int(Qt.ItemDataRole.UserRole) + 202


class MainWindow(QMainWindow, Ui_MainWindow):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.setupUi(self)

        # statusbar - progress bar (긴 작업 진행 표시 / UI 블로킹 최소화)
        self._status_progress_bar = QProgressBar(self)
        self._status_progress_bar.setVisible(False)
        self._status_progress_bar.setTextVisible(True)
        self._status_progress_bar.setRange(0, 100)
        self._status_progress_bar.setValue(0)
        try:
            self.statusbar.addPermanentWidget(self._status_progress_bar)
        except Exception:
            pass
        self._statusbar_prev_message: str = ""

        # (runtime) YTMusic 저장 작업용 워커 스레드 핸들
        self._ytmusic_save_thread: QThread | None = None
        self._ytmusic_save_worker: QObject | None = None

        # (runtime) YTMusic 일괄 저장(batch) 상태
        self._ytmusic_batch_active: bool = False
        self._ytmusic_batch_store_ids: list[int] = []
        self._ytmusic_batch_index: int = 0
        self._ytmusic_batch_success: int = 0
        self._ytmusic_batch_failed: int = 0
        self._ytmusic_batch_skipped: int = 0
        self._ytmusic_batch_current_store_id: int | None = None
        self._ytmusic_batch_current_store_name: str = ""
        self._ytmusic_batch_current_title: str = ""


        # 1) DB 연결 및 스키마 준비
        try:
            self.db = open_db()
            init_schema(self.db)
            self._debug_dump_core_db_counts()
            # 요청에 따라 기간이 지난 홍보곡을 삭제하지 않음. 
            # purge_expired_campaigns(self.db)
        except Exception as e:
            QMessageBox.critical(self, "DB Error", str(e))
            raise

        # ---------------------------
        # 매장 탭
        # ---------------------------
        self.store_model = QSqlTableModel(self, self.db)
        self.store_model.setTable("stores")
        self.store_model.setEditStrategy(QSqlTableModel.EditStrategy.OnManualSubmit)  # Save 버튼에서 commit
        self.store_model.select()
        

        self.store_model.setHeaderData(0, Qt.Orientation.Horizontal, "ID (수정 X)")
        self.store_model.setHeaderData(1, Qt.Orientation.Horizontal, "매장명")
        self.store_model.setHeaderData(2, Qt.Orientation.Horizontal, "가맹 시작일")
        self.store_model.setHeaderData(3, Qt.Orientation.Horizontal, "마지막 생성 시각(수정 X)")
        self.store_model.setHeaderData(4, Qt.Orientation.Horizontal, "휴무 마스크")
        self.store_model.setHeaderData(5, Qt.Orientation.Horizontal, "바뀐 곡수")
        self.store_model.setHeaderData(6, Qt.Orientation.Horizontal, "주차")
        self.store_model.setHeaderData(7, Qt.Orientation.Horizontal, "주차 시작-끝 날짜")
       
        # (NEW) 가상 체크박스 컬럼(A-2): stores 모델 위에 Proxy를 씌워 0열에 체크박스를 추가한다.
        store_id_col = self.store_model.fieldIndex("store_id")
        self.store_select_proxy = StoreSelectionProxyModel(self.store_model, store_id_col, self)
        self.CustomerList.setModel(self.store_select_proxy)
        self.CustomerList.setSortingEnabled(True)
        # 엑셀처럼 '셀 단위' 선택이 가능해야 TSV 복사/붙여넣기에서 selectedIndexes()가 정상 동작한다.
        self.CustomerList.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        self.CustomerList.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.CustomerList.clicked.connect(self._on_customer_list_clicked)
        # Ctrl+C / Ctrl+V (TSV) - 매장 탭 시트: 2번(매장명)~8번(주차 시작-끝 날짜) 열만 허용
        self._customer_cp_filter = TSVCopyPasteFilter(
            self.CustomerList,
            self._paste_into_customer_table,
            self._copy_from_customer_table,
        )
        self.CustomerList.installEventFilter(self._customer_cp_filter)


        # (추가) 매장 탭 시트: 작은 메타 컬럼(체크/ID/휴무/바뀐 곡수/주차)은 폭을 기존 대비 약 1/3로 줄이고,
        # 우측에 총 곡수/총 길이(분) 컬럼을 Read-only로 표시한다.
        try:
            for c in (0, 1, 5, 6, 7):
                w = int(self.CustomerList.columnWidth(c) or 0)
                if w > 0:
                    self.CustomerList.setColumnWidth(c, max(30, (w // 3)*2))
            # 우측 (가상 컬럼)
            self.CustomerList.setColumnWidth(9, 80)   # 총 곡수
            self.CustomerList.setColumnWidth(10, 100)  # 총 길이(분)
        except Exception:
            pass

        self.SearchButton.clicked.connect(self.apply_store_filter)
        self.saveButton.clicked.connect(self.save_changes)
        self.addStoreButton = QPushButton("매장 추가")
        self.removeStoreButton = QPushButton("매장 삭제")

        # 기존 레이아웃: [spacer][saveButton] 이므로 spacer 앞에 끼워 넣는다.
        self.horizontalLayout_6.insertWidget(0, self.addStoreButton)
        self.horizontalLayout_6.insertWidget(1, self.removeStoreButton)

        # 메뉴바 QAction과 동일한 핸들러를 연결
        self.addStoreButton.clicked.connect(self.add_store_row)
        self.removeStoreButton.clicked.connect(self.remove_selected_store)

        # (NEW) A-2: 전체 선택/해제 + 플레이리스트 일괄 생성/삭제 버튼(동적 추가)
        self.selectAllStoresButton = QPushButton("전체 선택")
        self.clearAllStoresButton = QPushButton("전체 해제")
        self.batchGeneratePlaylistButton = QPushButton("플레이리스트 일괄 생성")
        self.batchGeneratePlaylistButton.setEnabled(False)
        self.batchClearPlaylistButton = QPushButton("플레이리스트 일괄 삭제")
        self.batchClearPlaylistButton.setEnabled(False)
        self.exportAllPlaylistsXlsxButton = QPushButton("엑셀 추출")
        self.batchGenerateReportButton = QPushButton("결과 보고서 일괄 생성")
        self.batchGenerateReportButton.setEnabled(False)


        self.horizontalLayout_6.insertWidget(2, self.selectAllStoresButton)
        self.horizontalLayout_6.insertWidget(3, self.clearAllStoresButton)
        self.horizontalLayout_6.insertWidget(4, self.batchGeneratePlaylistButton)
        self.horizontalLayout_6.insertWidget(5, self.batchClearPlaylistButton)
        self.horizontalLayout_6.insertWidget(6, self.exportAllPlaylistsXlsxButton)
        self.horizontalLayout_6.insertWidget(7, self.batchGenerateReportButton)
        self.selectAllStoresButton.clicked.connect(self.store_select_proxy.check_all)
        self.clearAllStoresButton.clicked.connect(self.store_select_proxy.uncheck_all)

        # 체크된 매장이 1개 이상일 때만 일괄 생성 버튼 활성화
        def _set_batch_playlist_buttons_enabled(n: int) -> None:
            self.batchGeneratePlaylistButton.setEnabled(n > 0)
            self.batchClearPlaylistButton.setEnabled(n > 0)
            self.batchGenerateReportButton.setEnabled(n > 0)

        self.store_select_proxy.checkedCountChanged.connect(_set_batch_playlist_buttons_enabled)

        self.batchGeneratePlaylistButton.clicked.connect(self.batch_generate_playlists_for_checked_stores)
        self.batchClearPlaylistButton.clicked.connect(self.batch_clear_playlists_for_checked_stores)
        self.exportAllPlaylistsXlsxButton.clicked.connect(self.export_all_store_playlists_to_xlsx)
        self.batchGenerateReportButton.clicked.connect(self.batch_generate_reports_for_checked_stores)
        
        # 일괄 유튜브 플리 생성 대비 YTMusic 연결 활성화
        self._on_enter_youtube_music_tab()
 
        # 초기 상태 반영
        self.store_select_proxy._emit_checked_count()


        # ---------------------------
        # 무드/시간대 구성 탭
        # ---------------------------
        self._setup_mood_time_tab()

        # ---------------------------
        # 매장별 플레이리스트 탭
        # ---------------------------
        self._setup_playlist_tab()

        # ---------------------------
        # 음원 불러오기(SongData) 탭
        # ---------------------------
        self._setup_songdata_tab()

        # ---------------------------
        # AI 플레이리스트 탭
        # ---------------------------
        self._setup_aiplaylist_tab()
        
        # ---------------------------
        # 홍보곡 탭 - setup/handlers
        # ---------------------------
        self._setup_promoted_song_tab()

        # ---------------------------
        # 유튜브 뮤직 연결 탭
        # ---------------------------
        self._setup_youtube_music_tab()

        # ---------------------------
        # 최신곡 크롤링 탭
        # ---------------------------
        self._setup_get_new_song_tab()

        # 탭 전환 시 dropdown 갱신 (매장 추가/삭제 반영)
        self.TabWidget.currentChanged.connect(self._handle_tab_changed)

        # 앱 시작 시(기본 탭 포함) 진입 로직을 한 번 실행
        QTimer.singleShot(0, lambda: self._handle_tab_changed(self.TabWidget.currentIndex()))

    def _debug_dump_core_db_counts(self) -> None:
        try:
            print(f"[DB] databaseName={self.db.databaseName()}")
            for table in (
                "stores",
                "time_blocks",
                "current_playlist_items",
                "songdata_playlists",
                "songdata_playlist_items",
                "tracks",
            ):
                q = QSqlQuery(self.db)
                q.prepare(f"SELECT COUNT(*) FROM {table};")
                if q.exec() and q.next():
                    print(f"[DB] {table}={int(q.value(0) or 0)}")
        except Exception as e:
            print(f"[DB] probe failed: {e}")

    # ---------------------------
    # 매장 탭 - handlers
    # ---------------------------
    def _on_customer_list_clicked(self, idx: QModelIndex):
        """CustomerList(매장 탭) 체크박스(가상 0열)를 마우스로 개별 토글."""
        if not idx.isValid():
            return
        if idx.column() != 0:
            return

        model = self.CustomerList.model()
        cur = model.data(idx, Qt.ItemDataRole.CheckStateRole)
        new_state = Qt.CheckState.Unchecked if cur == Qt.CheckState.Checked else Qt.CheckState.Checked
        model.setData(idx, new_state, Qt.ItemDataRole.CheckStateRole)
    
    def apply_store_filter(self):
        text = self.SearchCustomer.text().strip()
        if not text:
            self.store_model.setFilter("")
            self.store_model.select()
            return

        safe = text.replace("'", "''")
        self.store_model.setFilter(f"name LIKE '%{safe}%'")
        self.store_model.select()

    def add_store_row(self):
        # 1) 필터가 켜져 있으면 새로 추가한 빈 매장명이 필터에 걸려서 화면에 안 보일 수 있음
        if self.store_model.filter():
            self.SearchCustomer.clear()
            self.store_model.setFilter("")
            self.store_model.select()

        row = self.store_model.rowCount()

        # 2) insert 성공 여부 확인 (실패하면 사용자에게 표시)
        if not self.store_model.insertRow(row):
            QMessageBox.warning(self, "Insert Failed", self.store_model.lastError().text())
            return

        # stores.changed_song_count은 NOT NULL(DEFAULT 0)로 추가되었으므로,
        # Qt 모델 insertRow가 NULL을 넣지 않도록 기본값(0)을 명시적으로 세팅한다.
        col_changed = self.store_model.fieldIndex("changed_song_count")
        if col_changed >= 0:
            self.store_model.setData(self.store_model.index(row, col_changed), "0")

        col_changed = self.store_model.fieldIndex("weeks")
        if col_changed >= 0:
            self.store_model.setData(self.store_model.index(row, col_changed), 0)


        # 3) 새로 추가된 행으로 스크롤 + 편집 포커스 이동
        src_idx = self.store_model.index(row, 1)  # stores: 1번 컬럼 = 매장명
        idx = self.store_select_proxy.mapFromSource(src_idx) if hasattr(self, "store_select_proxy") else src_idx
        self.CustomerList.setCurrentIndex(idx)
        self.CustomerList.scrollTo(idx, QAbstractItemView.ScrollHint.PositionAtCenter)
        self.CustomerList.edit(idx)


    def remove_selected_store(self):
        idx = self.CustomerList.currentIndex()
        if not idx.isValid():
            return
        self.store_model.removeRow(idx.row())

    def focus_edit_current_cell(self):
        idx = self.CustomerList.currentIndex()
        if not idx.isValid():
            return
        # 체크박스(0열)를 잡은 상태에서 '매장 변경'을 누르면 이름 칼럼으로 이동
        if idx.column() == 0:
            idx = self.CustomerList.model().index(idx.row(), 2)
        self.CustomerList.edit(idx)

    # ---------------------------
    # 매장 탭 - spreadsheet (TSV copy/paste: 2번~8번 열만 허용)
    # ---------------------------
    def _customer_tsv_columns(self) -> list[int]:
        """CustomerList에서 TSV copy/paste를 허용할 컬럼 목록(가시 컬럼 기준).

        - 2번(매장명) ~ 8번(주차 시작-끝 날짜)만 허용
        - 숨김 컬럼은 제외
        """
        table = getattr(self, "CustomerList", None)
        if table is None:
            return []
        model = table.model()
        if model is None:
            return []

        max_col = int(model.columnCount()) if hasattr(model, "columnCount") else 0
        allowed = [c for c in range(2, 9) if c < max_col and not table.isColumnHidden(c)]
        return allowed

    def _copy_from_customer_table(self) -> None:
        table = getattr(self, "CustomerList", None)
        if table is None:
            return
        model = table.model()
        if model is None:
            return

        sel = table.selectionModel()
        if sel is None or not sel.hasSelection():
            return

        allowed_cols = self._customer_tsv_columns()
        if not allowed_cols:
            return
        allowed_set = set(allowed_cols)

        indexes = [i for i in sel.selectedIndexes() if i.isValid() and i.column() in allowed_set]
        if not indexes:
            return

        min_r = min(i.row() for i in indexes)
        max_r = max(i.row() for i in indexes)

        selected = {(i.row(), i.column()) for i in indexes}

        # 허용 컬럼(2~8) 중에서, 선택된 컬럼 범위를 '엑셀스러운' 연속 범위로 확장
        sel_cols = sorted({i.column() for i in indexes}, key=lambda c: allowed_cols.index(c))
        if not sel_cols:
            return

        min_pos = min(allowed_cols.index(c) for c in sel_cols)
        max_pos = max(allowed_cols.index(c) for c in sel_cols)
        cols = allowed_cols[min_pos : max_pos + 1]

        lines = []
        for r in range(min_r, max_r + 1):
            row = []
            for c in cols:
                if (r, c) in selected:
                    v = model.data(model.index(r, c), Qt.ItemDataRole.DisplayRole)
                    row.append("" if v is None else str(v))
                else:
                    row.append("")
            lines.append("\t".join(row))

        QApplication.clipboard().setText("\n".join(lines))

    def _paste_into_customer_table(self) -> None:
        table = getattr(self, "CustomerList", None)
        if table is None:
            return
        model = table.model()
        if model is None:
            return

        allowed_cols = self._customer_tsv_columns()
        if not allowed_cols:
            return

        raw = QApplication.clipboard().text() or ""
        raw = raw.strip("\n\r")
        if not raw.strip():
            return

        rows = raw.splitlines()
        data = [r.split("\t") for r in rows]
        if not data:
            return

        # 붙여넣기 시작 위치: 현재 셀(없으면 선택 첫 셀) 기준, 컬럼은 허용 범위 밖이면 첫 허용 컬럼으로 보정
        cur = table.currentIndex()
        if cur.isValid():
            sr, sc = cur.row(), cur.column()
        else:
            sel = table.selectionModel()
            if sel and sel.hasSelection():
                first = sel.selectedIndexes()[0]
                sr, sc = first.row(), first.column()
            else:
                sr, sc = 0, allowed_cols[0]

        start_pos = allowed_cols.index(sc) if sc in allowed_cols else 0

        rc = int(model.rowCount()) if hasattr(model, "rowCount") else 0
        for r_off, row in enumerate(data):
            tr = sr + r_off
            if tr >= rc:
                break  # stores 테이블은 자동 행 확장을 하지 않음(최소 파괴)

            for c_off, cell in enumerate(row):
                pos = start_pos + c_off
                if pos >= len(allowed_cols):
                    break
                tc = allowed_cols[pos]
                idx = model.index(tr, tc)
                try:
                    if not (model.flags(idx) & Qt.ItemFlag.ItemIsEditable):
                        continue
                except Exception:
                    pass
                model.setData(idx, cell, Qt.ItemDataRole.EditRole)


    def save_changes(self):
        if self.db.transaction():
            ok = self.store_model.submitAll()
            if ok and self.db.commit():
                # 매장 변경이 확정되었으니 dropdown도 최신화
                self.refresh_store_dropdown(keep_current=True)
                self.refresh_playlist_store_dropdown(keep_current=True)
                return
            self.db.rollback()
        else:
            ok = self.store_model.submitAll()

        QMessageBox.warning(self, "Save Failed", self.store_model.lastError().text())
        self.store_model.revertAll()


    def batch_generate_playlists_for_checked_stores(self):
        """선택(체크)된 매장들에 대해 플레이리스트를 일괄 생성.

        - PlaylistTab의 '갱신/삽입' 버튼과 동일하게 self._generate_playlist_for_store(store_id)를 사용한다.
        - 생성 성공 후 stores.last_playlist_generated_at 갱신은 _generate_playlist_for_store 내부에서 처리된다.
        """
        if not hasattr(self, "store_select_proxy"):
            return

        store_ids = self.store_select_proxy.checked_store_ids()
        if not store_ids:
            return

        # PlaylistTab이 편집(dirty) 상태이고, 현재 매장이 대상에 포함되면 동일한 경고/처리를 적용
        cur_pl_store = getattr(self, "_current_playlist_store_id", None)
        if getattr(self, "_playlist_dirty", False) and cur_pl_store in store_ids:
            msg = (
                "플레이리스트가 편집된 상태입니다. 일괄 생성을 진행하면 현재 편집 내용이 사라질 수 있습니다. "
                "어떻게 할까요?"
            )
            buttons = (
                QMessageBox.StandardButton.Save
                | QMessageBox.StandardButton.Discard
                | QMessageBox.StandardButton.Cancel
            )
            choice = QMessageBox.question(self, "Unsaved Changes", msg, buttons)
            if choice == QMessageBox.StandardButton.Save:
                if not self.save_edited_playlist_changes():
                    return
            elif choice == QMessageBox.StandardButton.Cancel:
                return
            else:
                # Discard
                self._playlist_dirty = False
                self.saveEditedPlIntoCustomerButton.setEnabled(False)

        # 실행 확인
        confirm = QMessageBox.question(
            self,
            "확인",
            f"선택된 {len(store_ids)}개 매장에 대해 플레이리스트를 일괄 생성합니다. 계속할까요?",
            QMessageBox.StandardButton.Ok | QMessageBox.StandardButton.Cancel,
        )
        if confirm != QMessageBox.StandardButton.Ok:
            return

        success = 0
        failed_store_id = None
        failed_reason = None

        for i, sid in enumerate(store_ids, start=1):
            try:
                try:
                    self.statusbar.showMessage(f"[Batch] ({i}/{len(store_ids)}) store_id={sid} 생성 중...")
                except Exception:
                    pass
                self._generate_playlist_for_store(int(sid))
                success += 1
            except Exception as e:
                failed_store_id = sid
                failed_reason = str(e)
                break

        # stores 테이블(마지막 생성 시각) 갱신 반영
        try:
            self.store_model.select()
        except Exception:
            pass
        
        # 매장 탭 시트 우측 통계 컬럼(총 곡수/총 길이) 갱신
        try:
            self.store_select_proxy.invalidate_playlist_stats_cache()
        except Exception:
            pass

        # 현재 PlaylistTab이 보고 있는 매장이 대상에 포함되었다면 화면도 갱신
        try:
            if cur_pl_store is not None and int(cur_pl_store) in store_ids:
                self._load_customer_playlist(int(cur_pl_store))
        except Exception:
            pass

        if failed_store_id is not None:
            QMessageBox.critical(
                self,
                "일괄 생성 실패",
                f"store_id={failed_store_id} 처리 중 오류가 발생하여 중단했습니다.\n\n{failed_reason}",
            )
            return

        QMessageBox.information(self, "완료", f"{success}개 매장에 대해 플레이리스트를 생성했습니다.")

        # (추가) 저장된 모든 매장: 매장별 1시트로 엑셀 저장
        try:
            all_store_ids = self._get_all_store_ids_for_export()
            xlsx_path = self._export_customer_playlists_to_xlsx_for_stores(all_store_ids)
            try:
                self.statusbar.showMessage(f"[CustomerTab] 엑셀 저장 완료: {xlsx_path}")
            except Exception:
                pass
        except Exception as e:
            try:
                QMessageBox.warning(self, "엑셀 저장 실패", str(e))
            except Exception:
                pass


        # (옵션) 선택된 매장들에 대해 YTMusic 플레이리스트도 일괄 생성
        try:
            do_yt = QMessageBox.question(
                self,
                "YTMusic",
                "선택된 매장 플레이리스트를 유튜브 뮤직에도 생성할까요?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
        except Exception:
            do_yt = QMessageBox.StandardButton.No

        if do_yt == QMessageBox.StandardButton.Yes:
            self._start_batch_save_playlists_into_ytmusic_for_stores([int(s) for s in store_ids])

    def export_all_store_playlists_to_xlsx(self) -> None:
        """매장 탭: '엑셀 추출' 버튼 - 저장된 모든 매장 플레이리스트를 매장별 1시트로 저장."""
        try:
            all_store_ids = self._get_all_store_ids_for_export()
            xlsx_path = self._export_customer_playlists_to_xlsx_for_stores(all_store_ids)
            try:
                QMessageBox.information(self, "완료", f"엑셀 저장 완료:\n{xlsx_path}")
            except Exception:
                pass
            try:
                self.statusbar.showMessage(f"[CustomerTab] 엑셀 저장 완료: {xlsx_path}")
            except Exception:
                pass
        except Exception as e:
            try:
                QMessageBox.warning(self, "엑셀 저장 실패", str(e))
            except Exception:
                pass

    def batch_generate_reports_for_checked_stores(self) -> None:
        """매장 탭: '결과 보고서 일괄 생성' 버튼 - 체크된 매장에 대해 결과 보고서 PDF/PNG를 생성."""
        store_ids = self.store_select_proxy.checked_store_ids()
        if not store_ids:
            return


        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        folder_name = f"결과보고서_{ts}"
        base_dir = Path(_app_db_path("_")).resolve().parent
        out_dir = base_dir / folder_name
        out_dir.mkdir(parents=True, exist_ok=True)

        def _safe_filename(s: str) -> str:
            s = (s or "").strip()
            return re.sub(r'[\\/:*?"<>|]', "_", s)

        ok = 0
        failed: list[str] = []

        # UI 재클릭 방지
        try:
            self.batchGenerateReportButton.setEnabled(False)
        except Exception:
            pass

        for sid in store_ids:
            try:
                q = QSqlQuery(self.db)
                q.prepare(
                    "SELECT name, IFNULL(week_start_end,''), IFNULL(weeks,0), IFNULL(changed_song_count,'0') "
                    "FROM stores WHERE store_id=?;"
                )
                q.addBindValue(int(sid))
                if (not q.exec()) or (not q.next()):
                    raise RuntimeError(q.lastError().text() or f"store_id={sid} not found")

                store_name = str(q.value(0))
                date_range = str(q.value(1))
                weeks = int(q.value(2)) if q.value(2) is not None else 0
                edited_songs = str(q.value(3))

                # 매장 탭 시트의 "총 곡수/총 길이(분)" 계산과 동일한 값 기반
                song_cnt, total_sec = self.store_select_proxy._playlist_stats_for_store(int(sid))
                total_minutes = int(round(float(total_sec) / 60.0, 1))

                out_pdf_name = f"{_safe_filename(store_name)}_{weeks}주차_{_safe_filename(date_range)}.pdf"
                out_pdf_path = out_dir / out_pdf_name
                make_playlist_pdf(
                    out_pdf=str(out_pdf_path),
                    bg_image_filename="결과_보고서_빈_양식.jpg",
                    store_name=store_name,
                    date_range=date_range,
                    songs_count=int(song_cnt),
                    total_minutes=int(total_minutes),
                    weeks=int(weeks),
                    edited_songs=str(edited_songs),
                )

                out_png_path = out_dir / (out_pdf_path.stem + ".png")
                pdf_to_png(pdf_path=str(out_pdf_path), out_png=str(out_png_path))

                ok += 1
                try:
                    self.statusbar.showMessage(f"[CustomerTab] 결과보고서 생성: {store_name}")
                except Exception:
                    pass
                try:
                    QApplication.processEvents()
                except Exception:
                    pass
            except Exception as e:
                failed.append(f"store_id={sid}: {e}")

        # 체크된 개수에 맞춰 다시 활성화
        try:
            self.batchGenerateReportButton.setEnabled(len(self.store_select_proxy.checked_store_ids()) > 0)
        except Exception:
            pass

        try:
            if ok == len(store_ids):
                QMessageBox.information(self, "완료", f"결과보고서 생성 완료:\n{out_dir}\n({ok}/{len(store_ids)}개)")
            else:
                msg = (
                    f"결과보고서 생성: {ok}/{len(store_ids)}개 성공\n"
                    f"폴더:\n{out_dir}\n\n"
                    f"실패(최대 10개):\n" + "\n".join(failed[:10])
                )
                QMessageBox.warning(self, "일부 실패", msg)
        except Exception:
            pass
        
        # PNG 변환 후, 중간 산출물(PDF) 정리: out_dir 내의 *.pdf 삭제
        try:
            for p in out_dir.glob("*.pdf"):
                try:
                    p.unlink()
                except Exception:
                    pass
        except Exception:
            pass



    def _get_all_store_ids_for_export(self) -> list[int]:
        """stores 테이블에 저장된 모든 store_id를 이름 기준으로 반환."""
        q = QSqlQuery(self.db)
        q.prepare("SELECT store_id FROM stores ORDER BY name COLLATE NOCASE ASC, store_id ASC;")
        if not q.exec():
            raise RuntimeError(q.lastError().text())

        out: list[int] = []
        while q.next():
            out.append(int(q.value(0)))
        return out


    def _export_customer_playlists_to_xlsx_for_stores(self, store_ids: list[int]) -> str:
        """선택된 매장들의 CustomerPlaylistTable 내용을 매장별 1시트로 엑셀 저장하고, 저장 경로를 반환."""
        ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        filename = f"{ts}_매장별_플레이리스트.xlsx"
        out_path = Path(_app_db_path(filename))

        wb = Workbook()
        try:
            if wb.active is not None:
                wb.remove(wb.active)
        except Exception:
            pass

        used_titles: set[str] = set()

        for sid in store_ids:
            store_name = self._get_store_name_for_export(int(sid))
            sheet_title = self._sanitize_excel_sheet_title(store_name, used_titles)
            ws = wb.create_sheet(title=sheet_title)

            # 헤더(= CustomerPlaylistTable)
            ws.append(["시간", "제목", "가수", "길이", "vlink"])

            # 데이터 행
            for r in self._collect_customer_playlist_rows_for_store(int(sid)):
                ws.append(r)
                row_no = ws.max_row
                vlink = (r[4] if len(r) >= 5 else "").strip()
                if vlink:
                    cell = ws.cell(row_no, 5)
                    cell.hyperlink = f"https://www.youtube.com/watch?v={vlink}"
                    cell.style = "Hyperlink"
                    cell.number_format = "@"

            # 보기 편하게: 첫 행 고정 + 대략적인 컬럼 폭
            try:
                ws.freeze_panes = "A2"
                ws.column_dimensions["A"].width = 18
                ws.column_dimensions["B"].width = 40
                ws.column_dimensions["C"].width = 28
                ws.column_dimensions["D"].width = 14
                ws.column_dimensions["E"].width = 18
            except Exception:
                pass

        if not wb.sheetnames:
            ws = wb.create_sheet(title="매장")
            ws.append(["시간", "제목", "가수", "길이", "vlink"])

        try:
            out_path.parent.mkdir(parents=True, exist_ok=True)
        except Exception:
            pass

        wb.save(out_path)
        return str(out_path)

    def _get_store_name_for_export(self, store_id: int) -> str:
        q = QSqlQuery(self.db)
        q.prepare("SELECT name FROM stores WHERE store_id = ?;")
        q.addBindValue(int(store_id))
        if q.exec() and q.next():
            return str(q.value(0))
        return f"store_{store_id}"

    def _sanitize_excel_sheet_title(self, raw_title: str, used: set[str]) -> str:
        # Excel 시트명 제약(길이 31, 금지문자 : \ / ? * [ ])
        title = re.sub(r"[:\\/?*\[\]]", "_", str(raw_title)).strip()
        if not title:
            title = "매장"
        title = title[:31]

        base = title
        n = 2
        while title in used:
            suffix = f"_{n}"
            if len(base) > 31 - len(suffix):
                title = base[: 31 - len(suffix)] + suffix
            else:
                title = base + suffix
            n += 1
        used.add(title)
        return title

    def _collect_customer_playlist_rows_for_store(self, store_id: int) -> list[list[str]]:
        """_load_customer_playlist와 동일한 형식(시간/제목/가수/길이/vlink)으로 행 데이터를 구성."""
        try:
            # 레거시/수동 데이터로 인해 expected_song_count가 0/NULL인 경우를 자동 복구
            self._repair_time_blocks_for_store(int(store_id))
        except Exception:
            pass

        qb = QSqlQuery(self.db)
        qb.prepare(
            "SELECT block_id, label, expected_song_count "
            "FROM time_blocks WHERE store_id = ? ORDER BY sort_key ASC;"
        )
        qb.addBindValue(int(store_id))
        if not qb.exec():
            raise RuntimeError(qb.lastError().text())

        blocks: list[tuple[int, str, int]] = []
        while qb.next():
            blocks.append((int(qb.value(0)), str(qb.value(1)), int(qb.value(2))))

        out_rows: list[list[str]] = []
        for block_id, label, expected in blocks:
            qit = QSqlQuery(self.db)
            qit.prepare(
                "SELECT c.position, t.title, t.artist, COALESCE(t.length_text, ''), COALESCE(t.vlink, '') "
                "FROM current_playlist_items c "
                "JOIN tracks t ON t.track_id = c.track_id "
                "WHERE c.block_id = ? ORDER BY c.position ASC;"
            )
            qit.addBindValue(int(block_id))
            if not qit.exec():
                raise RuntimeError(qit.lastError().text())

            existing: dict[int, tuple[str, str, str, str]] = {}
            while qit.next():
                pos = int(qit.value(0))
                existing[pos] = (str(qit.value(1)), str(qit.value(2)), str(qit.value(3)), str(qit.value(4)))

            for pos in range(1, int(expected) + 1):
                time_text = label if pos == 1 else ""
                title, artist, length_text, vlink = existing.get(pos, ("", "", "", ""))
                out_rows.append([time_text, title, artist, length_text, vlink])

        return out_rows        

    def batch_clear_playlists_for_checked_stores(self):
        """선택(체크)된 매장들에 대해 현재 플레이리스트를 일괄 삭제(비움).

        - current_playlist_items는 block_id(time_blocks) 기준이므로, store_id에 해당하는 모든 block_id의 아이템을 삭제한다.
        - PlaylistTab이 편집(dirty) 상태이고, 현재 매장이 대상에 포함되면 동일한 경고/처리를 적용한다.
        """
        if not hasattr(self, "store_select_proxy"):
            return

        store_ids = self.store_select_proxy.checked_store_ids()
        if not store_ids:
            return

        # PlaylistTab이 편집(dirty) 상태이고, 현재 매장이 대상에 포함되면 경고/처리를 적용
        cur_pl_store = getattr(self, "_current_playlist_store_id", None)
        if getattr(self, "_playlist_dirty", False) and cur_pl_store in store_ids:
            msg = (
                "플레이리스트가 편집된 상태입니다. 일괄 삭제를 진행하면 현재 편집 내용이 사라집니다. "
                "어떻게 할까요?"
            )
            buttons = (
                QMessageBox.StandardButton.Save
                | QMessageBox.StandardButton.Discard
                | QMessageBox.StandardButton.Cancel
            )
            choice = QMessageBox.question(self, "Unsaved Changes", msg, buttons)
            if choice == QMessageBox.StandardButton.Save:
                if not self.save_edited_playlist_changes():
                    return
            elif choice == QMessageBox.StandardButton.Cancel:
                return
            else:
                # Discard
                self._playlist_dirty = False
                self.saveEditedPlIntoCustomerButton.setEnabled(False)

        confirm = QMessageBox.question(
            self,
            "확인",
            f"선택된 {len(store_ids)}개 매장의 현재 플레이리스트를 모두 삭제합니다. 계속할까요?",
            QMessageBox.StandardButton.Ok | QMessageBox.StandardButton.Cancel,
        )
        if confirm != QMessageBox.StandardButton.Ok:
            return

        success = 0
        failed_store_id = None
        failed_reason = None

        for i, sid in enumerate(store_ids, start=1):
            try:
                try:
                    self.statusbar.showMessage(f"[Batch] ({i}/{len(store_ids)}) store_id={sid} 삭제 중...")
                except Exception:
                    pass
                self._clear_current_playlist_for_store(int(sid))
                success += 1
            except Exception as e:
                failed_store_id = sid
                failed_reason = str(e)
                break

        # 매장 탭 시트 우측 통계 컬럼(총 곡수/총 길이) 갱신
        try:
            self.store_select_proxy.invalidate_playlist_stats_cache()
        except Exception:
            pass

        # 현재 PlaylistTab이 보고 있는 매장이 대상에 포함되었다면 화면도 갱신
        try:
            if cur_pl_store is not None and int(cur_pl_store) in store_ids:
                self._load_customer_playlist(int(cur_pl_store))
        except Exception:
            pass

        if failed_store_id is not None:
            QMessageBox.critical(
                self,
                "일괄 삭제 실패",
                f"store_id={failed_store_id} 처리 중 오류가 발생하여 중단했습니다.\n\n{failed_reason}",
            )
            return

        QMessageBox.information(self, "완료", f"{success}개 매장의 플레이리스트를 삭제했습니다.")

    def _clear_current_playlist_for_store(self, store_id: int) -> None:
        """store_id에 해당하는 time_blocks의 current_playlist_items를 모두 삭제한다."""
        if not self.db.transaction():
            raise RuntimeError(f"DB transaction start failed: {self.db.lastError().text()}")

        try:
            q = QSqlQuery(self.db)
            q.prepare(
                "DELETE FROM current_playlist_items "
                "WHERE block_id IN (SELECT block_id FROM time_blocks WHERE store_id = ?);"
            )
            q.addBindValue(int(store_id))
            if not q.exec():
                raise RuntimeError(q.lastError().text())

            if not self.db.commit():
                raise RuntimeError(f"DB commit failed: {self.db.lastError().text()}")
        except Exception:
            self.db.rollback()
            raise

    # ---------------------------
    # 무드/시간대 구성 탭 - setup
    # ---------------------------
    def _setup_mood_time_tab(self):
        self.time_model = TimeBlocksModel(self, self.db)
        self.moodAndTimeList.setModel(self.time_model)
        self.moodAndTimeList.setSortingEnabled(True)

        # 표시 칼럼: label, mood 만 노출
        hide_cols = [
            TimeBlocksModel.COL_BLOCK_ID,
            TimeBlocksModel.COL_STORE_ID,
            TimeBlocksModel.COL_START_MIN,
            TimeBlocksModel.COL_END_MIN,
            TimeBlocksModel.COL_DURATION_MIN,
            TimeBlocksModel.COL_EXPECTED_SONG_COUNT,
            TimeBlocksModel.COL_SORT_KEY,
        ]
        for c in hide_cols:
            self.moodAndTimeList.setColumnHidden(c, True)

        # mood 컬럼을 songdata_playlists.name 기반 드롭다운으로 편집
        self._mood_combo_delegate = AIPlaylistComboDelegate(
            self.moodAndTimeList,
            items_provider=self._get_songdata_playlist_names,
            editable=True,   # 필요하면 True로 바꾸면 직접 입력도 허용
        )
        self.moodAndTimeList.setItemDelegateForColumn(
            TimeBlocksModel.COL_MOOD,
            self._mood_combo_delegate
        )
        
        # (선택) 컬럼 폭 자동 조정
        header = self.moodAndTimeList.horizontalHeader()
        header.setStretchLastSection(True)

        # Ctrl+C / Ctrl+V (TSV) + Delete/Backspace (선택 셀 비우기)
        self._mood_time_cp_filter = TSVCopyPasteFilter(
            self.moodAndTimeList,
            self._paste_into_mood_time_table,
            self._copy_from_mood_time_table,
        )
        self.moodAndTimeList.installEventFilter(self._mood_time_cp_filter)

        self._mood_time_delete_filter = PutTableDeleteClearFilter(
            self.moodAndTimeList,
            self._mood_time_clear_selection,
        )
        self.moodAndTimeList.installEventFilter(self._mood_time_delete_filter)


        # 이 레이아웃이 proto.ui에서 빈 상태라 버튼을 동적으로 추가
        self.addTimeBlockButton = QPushButton("행 추가")
        self.removeTimeBlockButton = QPushButton("행 삭제")
        self.horizontalLayout_5.addWidget(self.addTimeBlockButton)
        self.horizontalLayout_5.addWidget(self.removeTimeBlockButton)

        self.addTimeBlockButton.clicked.connect(self.add_time_block_row)
        self.removeTimeBlockButton.clicked.connect(self.remove_selected_time_block)

        self.customerDropdown.currentIndexChanged.connect(self._on_store_selected)
        self.saveMoodTimeButton.clicked.connect(self.save_mood_time_changes)

        # 초기 dropdown 로딩 (앱 시작 시 무드 탭이 기본으로 선택되어 있음)
        self.refresh_store_dropdown(keep_current=False)

    def _handle_tab_changed(self, idx: int):
        # 탭 진입 시 dropdown 갱신 (불필요한 query 최소화)
        if self.TabWidget.widget(idx) is self.CustomerTab:
            # 매장 탭 진입 시: 매장별 총 곡수/총 길이(분) 컬럼을 최신 DB 상태로 갱신
            try:
                if hasattr(self, "store_select_proxy"):
                    self.store_select_proxy.invalidate_playlist_stats_cache()
            except Exception:
                pass        
        
        if self.TabWidget.widget(idx) is self.MoodAndTimeTab:
            self.refresh_store_dropdown(keep_current=True)
        elif self.TabWidget.widget(idx) is self.PlaylistTab:
            self._on_enter_youtube_music_tab()
            self.refresh_playlist_store_dropdown(keep_current=True)
        elif self.TabWidget.widget(idx) is self.SongDataTab:
            self.refresh_songdata_dropdown(keep_current=True)
        elif hasattr(self, 'AIPlaylistTab') and self.TabWidget.widget(idx) is self.AIPlaylistTab:
            self.refresh_ai_playlist_dropdown(keep_current=True)
            self._load_ai_put_drafts()
        elif self.TabWidget.widget(idx) is self.PromotedSongTab:
            self._on_enter_promoted_song_tab()
        elif hasattr(self, "YoutubeMusicTab") and self.TabWidget.widget(idx) is self.YoutubeMusicTab:
            self._on_enter_youtube_music_tab()


    # ---------------------------
    # 공통 유틸 - time_blocks 파생 컬럼 자동 복구(레거시 DB 대응)
    # ---------------------------
    def _repair_time_blocks_for_store(self, store_id: int) -> None:
        """time_blocks의 파생 컬럼(start/end/duration/expected/sort_key)이 비정상(0/NULL)인 경우 label로부터 재계산하여 복구.

        - 과거 DB/수동 입력 등으로 expected_song_count가 0인 경우,
          매장별 플레이리스트 탭이 '행 0개'로 보이는 현상을 방지하기 위함.
        - label이 잘못된 형식이면 예외를 발생시켜 사용자가 무드/시간대 구성 탭에서 수정하도록 유도.
        """
        q = QSqlQuery(self.db)
        q.prepare(
            "SELECT block_id, label, start_min, end_min, duration_min, expected_song_count, sort_key "
            "FROM time_blocks WHERE store_id = ?;"
        )
        q.addBindValue(int(store_id))
        if not q.exec():
            raise RuntimeError(q.lastError().text())

        rows = []
        while q.next():
            rows.append(
                (
                    int(q.value(0)),
                    str(q.value(1)),
                    q.value(2),
                    q.value(3),
                    q.value(4),
                    q.value(5),
                    q.value(6),
                )
            )

        need_fix = []
        for block_id, label, start_min, end_min, duration_min, expected, sort_key in rows:
            exp_i = int(expected) if expected is not None else 0
            bad = (
                (exp_i < 1)
                or (start_min is None)
                or (end_min is None)
                or (duration_min is None)
                or (sort_key is None)
            )
            if bad:
                need_fix.append((block_id, label))

        if not need_fix:
            return

        if not self.db.transaction():
            raise RuntimeError(f"DB transaction start failed: {self.db.lastError().text()}")

        try:
            qu = QSqlQuery(self.db)
            qu.prepare(
                "UPDATE time_blocks "
                "SET label = ?, start_min = ?, end_min = ?, duration_min = ?, expected_song_count = ?, sort_key = ? "
                "WHERE block_id = ?;"
            )

            for block_id, label in need_fix:
                try:
                    normalized, start_min, end_min, duration_min, expected_song_count = parse_time_label(label)
                except Exception as e:
                    raise RuntimeError(
                        "시간 블록(label) 형식이 잘못되어 자동 복구할 수 없습니다.\\n"
                        f"- block_id={block_id}, label='{label}'\\n"
                        "무드/시간대 구성 탭에서 해당 행을 수정 후 저장하세요.\\n\\n"
                        f"원인: {e}"
                    )

                qu.bindValue(0, normalized)
                qu.bindValue(1, int(start_min))
                qu.bindValue(2, int(end_min))
                qu.bindValue(3, int(duration_min))
                qu.bindValue(4, int(expected_song_count))
                qu.bindValue(5, int(start_min))  # sort_key = start_min 정책
                qu.bindValue(6, int(block_id))
                if not qu.exec():
                    raise RuntimeError(qu.lastError().text())

            if not self.db.commit():
                raise RuntimeError(f"DB commit failed: {self.db.lastError().text()}")
        except Exception:
            self.db.rollback()
            raise

    # ---------------------------
    # 무드/시간대 구성 탭 - dropdown / load
    # ---------------------------
    def refresh_store_dropdown(self, keep_current: bool = True):
        prev_store_id = self.customerDropdown.currentData() if keep_current else None

        self.customerDropdown.blockSignals(True)
        try:
            self.customerDropdown.clear()

            q = QSqlQuery(self.db)
            if not q.exec("SELECT store_id, name FROM stores ORDER BY name;"):
                raise RuntimeError(q.lastError().text())

            while q.next():
                store_id = q.value(0)
                name = q.value(1)
                self.customerDropdown.addItem(name, store_id)

            # 선택 복원
            if prev_store_id is not None:
                i = self.customerDropdown.findData(prev_store_id)
                if i >= 0:
                    self.customerDropdown.setCurrentIndex(i)
        finally:
            self.customerDropdown.blockSignals(False)

        # dropdown이 비어있지 않다면 현재 선택값으로 로드
        self._on_store_selected()

    def _maybe_handle_dirty_time_model(self) -> bool:
        if not self.time_model.isDirty():
            return True

        msg = "변경사항이 저장되지 않았습니다. 저장하시겠습니까?"
        buttons = (
            QMessageBox.StandardButton.Save
            | QMessageBox.StandardButton.Discard
            | QMessageBox.StandardButton.Cancel
        )
        choice = QMessageBox.question(self, "Unsaved Changes", msg, buttons)
        if choice == QMessageBox.StandardButton.Save:
            return self.save_mood_time_changes()
        if choice == QMessageBox.StandardButton.Discard:
            self.time_model.revertAll()
            return True
        return False  # Cancel

    def _on_store_selected(self):
        new_store_id = self.customerDropdown.currentData()

        if new_store_id is None:
            self.time_model.set_store(None)
            return

        # store 변경 전에 dirty 체크
        if self.time_model._current_store_id is not None and int(new_store_id) != int(self.time_model._current_store_id):
            if not self._maybe_handle_dirty_time_model():
                # 선택 되돌리기
                prev = self.time_model._current_store_id
                self.customerDropdown.blockSignals(True)
                try:
                    i = self.customerDropdown.findData(prev)
                    if i >= 0:
                        self.customerDropdown.setCurrentIndex(i)
                finally:
                    self.customerDropdown.blockSignals(False)
                return

        self.time_model.set_store(int(new_store_id))

    # ---------------------------
    # 무드/시간대 구성 탭 - row add/remove
    # ---------------------------
    def add_time_block_row(self):
        store_id = self.customerDropdown.currentData()
        if store_id is None:
            QMessageBox.information(self, "Info", "먼저 매장을 선택하세요.")
            return

        row = self.time_model.rowCount()
        self.time_model.insertRow(row)

        # 필수: store_id를 채워야 filter 조건에 부합하고 FK도 충족
        self.time_model.setData(self.time_model.index(row, TimeBlocksModel.COL_STORE_ID), int(store_id), Qt.ItemDataRole.EditRole)

        # 새 행은 '시간'부터 입력하도록 포커스
        idx = self.time_model.index(row, TimeBlocksModel.COL_LABEL)
        self.moodAndTimeList.setCurrentIndex(idx)
        self.moodAndTimeList.edit(idx)

    def remove_selected_time_block(self):
        idx = self.moodAndTimeList.currentIndex()
        if not idx.isValid():
            return
        self.time_model.removeRow(idx.row())
    
    # ---------------------------
    # 무드/시간대 구성 탭 - spreadsheet (TSV copy/paste, 다중 셀 삭제)
    # ---------------------------
    def _mood_time_visible_columns(self) -> list[int]:
        model = getattr(self, "time_model", None)
        table = getattr(self, "moodAndTimeList", None)
        if model is None or table is None:
            return []
        return [c for c in range(model.columnCount()) if not table.isColumnHidden(c)]

    def _copy_from_mood_time_table(self) -> None:
        table = getattr(self, "moodAndTimeList", None)
        model = getattr(self, "time_model", None)
        if table is None or model is None:
            return

        sel = table.selectionModel()
        if sel is None or not sel.hasSelection():
            return

        indexes = [i for i in sel.selectedIndexes() if i.isValid()]
        if not indexes:
            return

        visible_cols = self._mood_time_visible_columns()
        if not visible_cols:
            return

        min_r = min(i.row() for i in indexes)
        max_r = max(i.row() for i in indexes)

        selected = {(i.row(), i.column()) for i in indexes}

        # visible columns 기반의 '엑셀스러운' 범위 추출
        sel_cols = sorted({i.column() for i in indexes if i.column() in visible_cols}, key=lambda c: visible_cols.index(c))
        if not sel_cols:
            return

        min_pos = min(visible_cols.index(c) for c in sel_cols)
        max_pos = max(visible_cols.index(c) for c in sel_cols)
        cols = visible_cols[min_pos : max_pos + 1]

        lines = []
        for r in range(min_r, max_r + 1):
            row = []
            for c in cols:
                if (r, c) in selected:
                    v = model.data(model.index(r, c), Qt.ItemDataRole.DisplayRole)
                    row.append("" if v is None else str(v))
                else:
                    row.append("")
            lines.append("\t".join(row))

        QApplication.clipboard().setText("\n".join(lines))

    def _paste_into_mood_time_table(self) -> None:
        table = getattr(self, "moodAndTimeList", None)
        model = getattr(self, "time_model", None)
        if table is None or model is None:
            return

        store_id = self.customerDropdown.currentData()
        if store_id is None:
            QMessageBox.information(self, "Info", "먼저 매장을 선택하세요.")
            return

        raw = QApplication.clipboard().text() or ""
        raw = raw.strip("\n\r")
        if not raw.strip():
            return

        rows = raw.splitlines()
        data = [r.split("\t") for r in rows]

        # 헤더 자동 스킵(가능한 경우)
        if data:
            head0 = (data[0][0].strip() if len(data[0]) >= 1 else "")
            head1 = (data[0][1].strip() if len(data[0]) >= 2 else "")
            if head0 in ("시간", "time", "Time") and head1 in ("무드", "mood", "Mood"):
                data = data[1:]

        if not data:
            return

        visible_cols = self._mood_time_visible_columns()
        if not visible_cols:
            return

        cur = table.currentIndex()
        if cur.isValid():
            sr, sc = cur.row(), cur.column()
        else:
            sel = table.selectionModel()
            if sel and sel.hasSelection():
                first = sel.selectedIndexes()[0]
                sr, sc = first.row(), first.column()
            else:
                sr, sc = 0, visible_cols[0]

        start_pos = visible_cols.index(sc) if sc in visible_cols else 0

        for r_off, row in enumerate(data):
            tr = sr + r_off

            # 필요 시 행 자동 확장(엑셀 붙여넣기처럼)
            while tr >= model.rowCount():
                new_row = model.rowCount()
                model.insertRow(new_row)
                model.setData(model.index(new_row, TimeBlocksModel.COL_STORE_ID), int(store_id), Qt.ItemDataRole.EditRole)

            for c_off, cell in enumerate(row):
                pos = start_pos + c_off
                if pos >= len(visible_cols):
                    break
                tc = visible_cols[pos]
                model.setData(model.index(tr, tc), cell, Qt.ItemDataRole.EditRole)

    def _mood_time_clear_selection(self) -> None:
        table = getattr(self, "moodAndTimeList", None)
        model = getattr(self, "time_model", None)
        if table is None or model is None:
            return

        sel = table.selectionModel()
        if sel is None or not sel.hasSelection():
            return

        indexes = [i for i in sel.selectedIndexes() if i.isValid()]
        if not indexes:
            return

        visible_cols = self._mood_time_visible_columns()
        allow = set(visible_cols)

        for idx in indexes:
            if idx.column() not in allow:
                continue
            model.setData(idx, "", Qt.ItemDataRole.EditRole)
        
    # ---------------------------
    # 무드/시간대 구성 탭 - Edit 시 플리 드롭다운
    # ---------------------------
    def _get_songdata_playlist_names(self) -> list[str]:
        names: list[str] = [""]
        q = QSqlQuery(self.db)
        if not q.exec("SELECT name FROM songdata_playlists ORDER BY name;"):
            return names
        while q.next():
            v = q.value(0)
            if v is not None:
                names.append(str(v))
        return names


    # ---------------------------
    # 무드/시간대 구성 탭 - save
    # ---------------------------
    def save_mood_time_changes(self) -> bool:
        # 사전 검증: label이 편집됐는데 파싱 실패한 케이스(혹은 미입력) 방지
        for r in range(self.time_model.rowCount()):
            label = self.time_model.data(self.time_model.index(r, TimeBlocksModel.COL_LABEL))
            if label is None or str(label).strip() == "":
                QMessageBox.warning(self, "Validation", f"{r+1}행: 시간(label)이 비어있습니다.")
                idx = self.time_model.index(r, TimeBlocksModel.COL_LABEL)
                self.moodAndTimeList.setCurrentIndex(idx)
                self.moodAndTimeList.edit(idx)
                return False
            try:
                # 저장 시점에서만 label을 정규화/파생 컬럼 갱신
                if not self.time_model.normalize_time_label_row(r, str(label)):
                    raise ValueError("시간 형식을 다시 확인하세요. (예: 21:30~23:00)")
            except Exception as e:
                QMessageBox.warning(self, "Validation", f"{r+1}행: {e}")
                idx = self.time_model.index(r, TimeBlocksModel.COL_LABEL)
                self.moodAndTimeList.setCurrentIndex(idx)
                self.moodAndTimeList.edit(idx)
                return False

        # FK 대응: time_blocks.label 변경/삭제가 campaign_slots.time_label에 의해 막히는 케이스 처리
        store_id = getattr(self.time_model, "_current_store_id", None)
        if store_id is None:
            store_id = self.customerDropdown.currentData()
        if store_id is None:
            QMessageBox.warning(self, "Validation", "매장을 먼저 선택하세요.")
            return False
        store_id_i = int(store_id)

        # DB에 저장된 기존 time_blocks.label을 block_id 기준으로 확보
        db_labels: dict[int, str] = {}
        q0 = QSqlQuery(self.db)
        q0.prepare("SELECT block_id, label FROM time_blocks WHERE store_id = ?;")
        q0.addBindValue(store_id_i)
        if not q0.exec():
            QMessageBox.warning(self, "Save Failed", q0.lastError().text())
            self.time_model.revertAll()
            return False
        while q0.next():
            bid = q0.value(0)
            lab = q0.value(1)
            if bid is None or lab is None:
                continue
            db_labels[int(bid)] = str(lab)

        # 모델의 최종 상태(정규화 반영 후) 기준으로 label 변경 매핑/삭제 라벨 계산
        model_block_ids: set[int] = set()
        label_migrations: list[tuple[str, str, int]] = []
        for r in range(self.time_model.rowCount()):
            bid_v = self.time_model.data(self.time_model.index(r, TimeBlocksModel.COL_BLOCK_ID))
            if bid_v is None or str(bid_v).strip() == "":
                continue
            bid = int(bid_v)
            model_block_ids.add(bid)

            old_label = db_labels.get(bid)
            new_label = self.time_model.data(self.time_model.index(r, TimeBlocksModel.COL_LABEL))
            new_label_s = str(new_label or "").strip()
            if old_label is not None and old_label != new_label_s:
                try:
                    _, start_min, end_min, _, _ = parse_time_label(new_label_s)
                    spans_midnight = 1 if end_min < start_min else 0
                except Exception:
                    spans_midnight = 0
                label_migrations.append((old_label, new_label_s, spans_midnight))

        deleted_labels = [lab for bid, lab in db_labels.items() if bid not in model_block_ids]
        if deleted_labels:
            placeholders = ",".join(["?"] * len(deleted_labels))
            qd = QSqlQuery(self.db)
            qd.prepare(
                f"SELECT DISTINCT time_label FROM campaign_slots "
                f"WHERE store_id = ? AND time_label IN ({placeholders});"
            )
            qd.addBindValue(store_id_i)
            for lab in deleted_labels:
                qd.addBindValue(lab)
            if not qd.exec():
                QMessageBox.warning(self, "Save Failed", qd.lastError().text())
                self.time_model.revertAll()
                return False

            referenced = []
            while qd.next():
                referenced.append(str(qd.value(0)))
            if referenced:
                QMessageBox.warning(
                    self,
                    "Validation",
                    "홍보곡 슬롯(campaign_slots)이 참조 중인 시간대는 삭제할 수 없습니다.\n"
                    "먼저 홍보곡 관리에서 슬롯을 삭제하거나, 해당 시간대의 label을 변경하여 이동시키세요.\n\n"
                    "참조 중인 시간대:\n" + "\n".join(referenced),
                )
                return False

        fail_reason = ""

        if self.db.transaction():
            # time_blocks.label 변경 + campaign_slots.time_label 갱신을 한 트랜잭션에서 완료
            qp = QSqlQuery(self.db)
            qp.exec("PRAGMA defer_foreign_keys = ON;")

            ok = self.time_model.submitAll()
            if not ok:
                fail_reason = self.time_model.lastError().text()

            if ok and label_migrations:
                for old_label, new_label, spans_midnight in label_migrations:
                    qu = QSqlQuery(self.db)
                    qu.prepare(
                        "UPDATE campaign_slots "
                        "SET time_label = ?, spans_midnight = ? "
                        "WHERE store_id = ? AND time_label = ?;"
                    )
                    qu.addBindValue(new_label)
                    qu.addBindValue(int(spans_midnight))
                    qu.addBindValue(store_id_i)
                    qu.addBindValue(old_label)
                    if not qu.exec():
                        ok = False
                        fail_reason = qu.lastError().text()
                        break

            if ok and self.db.commit():
                return True

            if not ok and not fail_reason:
                fail_reason = self.db.lastError().text()

            self.db.rollback()
        else:
            ok = self.time_model.submitAll()
            if not ok:
                fail_reason = self.time_model.lastError().text()
        

        # 실패 시: 에러 표시 + 모델 롤백
        QMessageBox.warning(self, "Save Failed", fail_reason or self.time_model.lastError().text())
        self.time_model.revertAll()
        return False

    # ---------------------------
    # 매장별 플레이리스트 탭 - 공통 유틸
    # ---------------------------
    def _touch_store_last_playlist_generated_at(self, store_id: int) -> str:
        """stores.last_playlist_generated_at 을 현재 시각(TEXT)으로 갱신.

        - 플레이리스트 '생성(갱신/삽입)' 또는 '수정사항 저장' 성공 시 호출한다.
        - 호출 시점이 트랜잭션 내부이면 같은 트랜잭션에 포함된다.
        """
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        q = QSqlQuery(self.db)
        q.prepare("UPDATE stores SET last_playlist_generated_at = ? WHERE store_id = ?;")
        q.addBindValue(ts)
        q.addBindValue(int(store_id))
        if not q.exec():
            raise RuntimeError(q.lastError().text())
        return ts

    # ---------------------------
    # 매장별 플레이리스트 탭 - setup
    # ---------------------------
    def _setup_playlist_tab(self):
        self._current_playlist_store_id: int | None = None
        self._playlist_dirty = False
        self._playlist_loading = False

        # 테이블 모델(편집 가능)
        self.customer_playlist_model = CustomerPlaylistModel(self)
        self.customer_playlist_model.setColumnCount(5)
        self.customer_playlist_model.setHorizontalHeaderLabels(["시간", "제목", "가수", "길이", "vlink"])

        self.customerPlaylistTable.setModel(self.customer_playlist_model)
        self.customerPlaylistTable.setSortingEnabled(False)  # 스프레드시트 형식(블록 그룹) 유지
        self.customerPlaylistTable.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        self.customerPlaylistTable.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.customerPlaylistTable.setEditTriggers(QAbstractItemView.EditTrigger.AllEditTriggers)

        header = self.customerPlaylistTable.horizontalHeader()
        header.setStretchLastSection(True)

        # 버튼 초기 상태
        self.insertPlIntoCustomerButton.setEnabled(False)
        self.saveEditedPlIntoCustomerButton.setEnabled(False)

        self.CopyPlaylistToTextButton.setEnabled(False)
        self.savePlIntoYTMusicButton.setEnabled(False)
        # 시그널
        self.plTabCustomerDropdown.currentIndexChanged.connect(self._on_playlist_store_selected)
        self.insertPlIntoCustomerButton.clicked.connect(self.generate_playlist_for_current_store)
        self.saveEditedPlIntoCustomerButton.clicked.connect(self.save_edited_playlist_changes)
        self.customer_playlist_model.itemChanged.connect(self._on_playlist_item_changed)

        self.CopyPlaylistToTextButton.clicked.connect(self.copy_playlist_to_text)
        self.savePlIntoYTMusicButton.clicked.connect(self.save_playlist_into_ytmusic_for_current_store)
        # 최초 dropdown 로딩 (앱 시작 시 기본 탭이 PlaylistTab일 수 있음)
        self.refresh_playlist_store_dropdown(keep_current=False)

    # ---------------------------
    # 매장별 플레이리스트 탭 - dropdown / load
    # ---------------------------
    def refresh_playlist_store_dropdown(self, keep_current: bool = True):
        prev_store_id = self.plTabCustomerDropdown.currentData() if keep_current else None

        self.plTabCustomerDropdown.blockSignals(True)
        try:
            self.plTabCustomerDropdown.clear()

            q = QSqlQuery(self.db)
            if not q.exec("SELECT store_id, name FROM stores ORDER BY name;"):
                raise RuntimeError(q.lastError().text())

            while q.next():
                store_id = int(q.value(0))
                name = str(q.value(1))
                self.plTabCustomerDropdown.addItem(name, store_id)

            if prev_store_id is not None:
                i = self.plTabCustomerDropdown.findData(prev_store_id)
                if i >= 0:
                    self.plTabCustomerDropdown.setCurrentIndex(i)
        finally:
            self.plTabCustomerDropdown.blockSignals(False)

        self._on_playlist_store_selected()

    def _maybe_handle_dirty_playlist_model(self) -> bool:
        if not self._playlist_dirty:
            return True

        msg = "플레이리스트 변경사항이 저장되지 않았습니다. 저장하시겠습니까?"
        buttons = (
            QMessageBox.StandardButton.Save
            | QMessageBox.StandardButton.Discard
            | QMessageBox.StandardButton.Cancel
        )
        choice = QMessageBox.question(self, "Unsaved Changes", msg, buttons)
        if choice == QMessageBox.StandardButton.Save:
            return self.save_edited_playlist_changes()
        if choice == QMessageBox.StandardButton.Discard:
            self._playlist_dirty = False
            self.saveEditedPlIntoCustomerButton.setEnabled(False)
            # 현재 선택 매장 기준으로 다시 로드
            sid = self.plTabCustomerDropdown.currentData()
            if sid is not None:
                self._load_customer_playlist(int(sid))
            return True
        return False  # Cancel

    def _on_playlist_store_selected(self):
        new_store_id = self.plTabCustomerDropdown.currentData()

        if new_store_id is None:
            self._current_playlist_store_id = None
            self.insertPlIntoCustomerButton.setEnabled(False)
            self.saveEditedPlIntoCustomerButton.setEnabled(False)
            self.CopyPlaylistToTextButton.setEnabled(False)
            self.savePlIntoYTMusicButton.setEnabled(False)
            self.customer_playlist_model.clear()
            self.customer_playlist_model.setHorizontalHeaderLabels(["시간", "제목", "가수", "길이","vlink"])
            return

        # store 변경 전에 dirty 체크
        if self._current_playlist_store_id is not None and int(new_store_id) != int(self._current_playlist_store_id):
            if not self._maybe_handle_dirty_playlist_model():
                # 선택 되돌리기
                prev = self._current_playlist_store_id
                self.plTabCustomerDropdown.blockSignals(True)
                try:
                    i = self.plTabCustomerDropdown.findData(prev)
                    if i >= 0:
                        self.plTabCustomerDropdown.setCurrentIndex(i)
                finally:
                    self.plTabCustomerDropdown.blockSignals(False)
                return

        self._current_playlist_store_id = int(new_store_id)

        # 매장을 선택하면 insert 버튼 활성화 (단, 시간 블록이 없으면 생성 불가)
        self.insertPlIntoCustomerButton.setEnabled(True)
        self.CopyPlaylistToTextButton.setEnabled(True)
        self.savePlIntoYTMusicButton.setEnabled(True)
        try:
            self._load_customer_playlist(int(new_store_id))
        except Exception as e:
            QMessageBox.critical(self, "Playlist Load Error", str(e))

    def _on_playlist_item_changed(self, item: QStandardItem):
        if self._playlist_loading:
            return
        self._playlist_dirty = True
        self.saveEditedPlIntoCustomerButton.setEnabled(True)

    def _load_customer_playlist(self, store_id: int) -> None:
        """현재 매장의 time_blocks + current_playlist_items를 스프레드시트 형식으로 로드."""
        self._playlist_loading = True
        # (FIX) do not block model signals; it prevents QTableView updates
        # self.customer_playlist_model.blockSignals(True)
        try:
            self.customer_playlist_model.clear()
            self.customer_playlist_model.setColumnCount(5)
            self.customer_playlist_model.setHorizontalHeaderLabels(["시간", "제목", "가수", "길이", "vlink"])


            # 레거시/수동 데이터로 인해 expected_song_count가 0/NULL인 경우를 자동 복구
            self._repair_time_blocks_for_store(int(store_id))

            # 시간 블록 조회
            qb = QSqlQuery(self.db)
            qb.prepare(
                "SELECT block_id, label, expected_song_count "
                "FROM time_blocks WHERE store_id = ? ORDER BY sort_key ASC;"
            )
            qb.addBindValue(int(store_id))
            if not qb.exec():
                raise RuntimeError(qb.lastError().text())

            blocks: list[tuple[int, str, int]] = []
            while qb.next():
                blocks.append((int(qb.value(0)), str(qb.value(1)), int(qb.value(2))))
            
            # statusbar: 총 곡 개수 / 매장 플레이리스트 전체 길이
            status_msg = "[PlaylistTab] 총 곡 0곡 / 총 길이 0:00"
            try:
                qs = QSqlQuery(self.db)
                qs.prepare(
                    "SELECT COUNT(*), COALESCE(SUM(COALESCE(t.length_sec, 0)), 0) "
                    "FROM current_playlist_items c "
                    "JOIN time_blocks tb ON tb.block_id = c.block_id "
                    "JOIN tracks t ON t.track_id = c.track_id "
                    "WHERE tb.store_id = ?;"
                )
                qs.addBindValue(int(store_id))
                if qs.exec() and qs.next():
                    total_tracks = int(qs.value(0))
                    total_len_sec = int(qs.value(1))
                    h = total_len_sec // 3600
                    m = (total_len_sec % 3600) // 60
                    s = total_len_sec % 60
                    total_len_text = f"{h}:{m:02d}:{s:02d}" if h > 0 else f"{m}:{s:02d}"
                    status_msg = f"[PlaylistTab] 총 곡 {total_tracks}곡 / 총 길이 {total_len_text}"
            except Exception:
                pass

            try:
                self.statusbar.showMessage(status_msg)
            except Exception:
                pass

            if not blocks:
                # 시간 블록이 없으면 테이블은 비우고 버튼만 안내
                self.insertPlIntoCustomerButton.setEnabled(False)
                self.insertPlIntoCustomerButton.setToolTip("선택한 매장에 시간대 블록이 없습니다. (무드/시간대 구성 탭에서 먼저 설정하세요.)")
                self._playlist_dirty = False
                self.saveEditedPlIntoCustomerButton.setEnabled(False)
                return

            self.insertPlIntoCustomerButton.setToolTip("")

            row = 0
            for block_id, label, expected in blocks:
                # 현재 저장된 곡(있으면) 로드
                qit = QSqlQuery(self.db)
                qit.prepare(
                    "SELECT c.position, t.title, t.artist, COALESCE(t.length_text, ''), COALESCE(t.vlink, '') "
                    "FROM current_playlist_items c "
                    "JOIN tracks t ON t.track_id = c.track_id "
                    "WHERE c.block_id = ? ORDER BY c.position ASC;"
                )
                qit.addBindValue(int(block_id))
                if not qit.exec():
                    raise RuntimeError(qit.lastError().text())

                existing: dict[int, tuple[str, str, str, str]] = {}
                while qit.next():
                    pos = int(qit.value(0))
                    existing[pos] = (str(qit.value(1)), str(qit.value(2)), str(qit.value(3)), str(qit.value(4)))

                for pos in range(1, int(expected) + 1):
                    time_text = label if pos == 1 else ""
                    title, artist, length_text, vlink = existing.get(pos, ("", "", "", ""))

                    it_time = QStandardItem(time_text)
                    it_title = QStandardItem(title)
                    it_artist = QStandardItem(artist)
                    it_len = QStandardItem(length_text)
                    it_vlink = QStandardItem(vlink)
                    
                    for it in (it_time, it_title, it_artist, it_len, it_vlink):
                        it.setData(int(block_id), CustomerPlaylistModel.ROLE_BLOCK_ID)
                        it.setData(int(pos), CustomerPlaylistModel.ROLE_POSITION)

                    self.customer_playlist_model.setItem(row, 0, it_time)
                    self.customer_playlist_model.setItem(row, 1, it_title)
                    self.customer_playlist_model.setItem(row, 2, it_artist)
                    self.customer_playlist_model.setItem(row, 3, it_len)
                    self.customer_playlist_model.setItem(row, 4, it_vlink)
                    row += 1

            self._playlist_dirty = False
            self.saveEditedPlIntoCustomerButton.setEnabled(False)

            try:
                self.statusbar.showMessage(status_msg)
            except Exception:
                pass

            # 보기 편하게: 첫 컬럼은 고정 폭, 나머지는 스트레치
            try:
                self.customerPlaylistTable.setColumnWidth(0, 120)
                self.customerPlaylistTable.setColumnWidth(1, 280)
                self.customerPlaylistTable.setColumnWidth(2, 200)
                self.customerPlaylistTable.setColumnWidth(3, 80)
                self.customerPlaylistTable.setColumnWidth(4, 140)
            except Exception:
                pass
        finally:
            # self.customer_playlist_model.blockSignals(False)
            self._playlist_loading = False

    
    def copy_playlist_to_text(self):
        """customerPlaylistTable의 '가수'+'제목'을 '가수 - 제목' 형식으로 클립보드에 복사."""
        if getattr(self, "_current_playlist_store_id", None) is None:
            return

        lines: list[str] = []
        m = self.customer_playlist_model
        for r in range(m.rowCount()):
            title_item = m.item(r, 1)
            artist_item = m.item(r, 2)
            title = (title_item.text().strip() if title_item else "")
            artist = (artist_item.text().strip() if artist_item else "")
            if not title or not artist:
                continue
            lines.append(f"{artist} - {title}")

        text = "\n".join(lines)
        try:
            QApplication.clipboard().setText(text)
        except Exception as e:
            QMessageBox.critical(self, "Copy Error", str(e))
            return

        QMessageBox.information(self, "복사 완료", f"{len(lines)}개 항목을 클립보드에 복사했습니다.")

    # ---------------------------
    # 매장별 플레이리스트 탭 - 생성(갱신/삽입)
    # ---------------------------
    
    
    
    def generate_playlist_for_current_store(self):
        store_id = self.plTabCustomerDropdown.currentData()
        if store_id is None:
            QMessageBox.information(self, "Info", "먼저 매장을 선택하세요.")
            return

        # 편집된 내용이 있으면 처리
        if self._playlist_dirty:
            msg = "플레이리스트가 편집된 상태입니다. 갱신/삽입을 진행하면 현재 편집 내용이 사라질 수 있습니다. 어떻게 할까요?"
            buttons = (
                QMessageBox.StandardButton.Save
                | QMessageBox.StandardButton.Discard
                | QMessageBox.StandardButton.Cancel
            )
            choice = QMessageBox.question(self, "Unsaved Changes", msg, buttons)
            if choice == QMessageBox.StandardButton.Save:
                if not self.save_edited_playlist_changes():
                    return
            elif choice == QMessageBox.StandardButton.Cancel:
                return
            else:
                # Discard
                self._playlist_dirty = False
                self.saveEditedPlIntoCustomerButton.setEnabled(False)

        try:
            self._generate_playlist_for_store(int(store_id))
            self._load_customer_playlist(int(store_id))
            self.store_model.select()
            QMessageBox.information(self, "완료", "플레이리스트 갱신/삽입이 완료되었습니다.")
        except Exception as e:
            QMessageBox.critical(self, "Playlist Error", str(e))

    def _generate_playlist_for_store(self, store_id: int) -> None:
        """time_blocks.mood를 기준으로 songdata에서 무작위로 샘플링하여 current_playlist_items를 재구성."""

        # 레거시/수동 데이터로 인해 expected_song_count가 0/NULL인 경우를 자동 복구
        self._repair_time_blocks_for_store(int(store_id))
        # 1) 시간 블록/무드 조회
        qb = QSqlQuery(self.db)
        qb.prepare(
            "SELECT block_id, label, mood, expected_song_count "
            "FROM time_blocks WHERE store_id = ? ORDER BY sort_key ASC;"
        )
        qb.addBindValue(int(store_id))
        if not qb.exec():
            raise RuntimeError(qb.lastError().text())

        blocks: list[dict] = []
        while qb.next():
            blocks.append(
                {
                    "block_id": int(qb.value(0)),
                    "label": str(qb.value(1)),
                    "mood": (str(qb.value(2)).strip() if qb.value(2) is not None else ""),
                    "expected": int(qb.value(3)),
                }
            )

        if not blocks:
            raise RuntimeError("선택한 매장에 시간대 블록이 없습니다. (무드/시간대 구성 탭에서 먼저 설정하세요.)")

        # 2) mood -> songdata_playlist_id 매핑 및 item 로드
        moods = sorted({b["mood"] for b in blocks})
        if "" in moods:
            # 어느 블록이 비어있는지 안내
            bad = [b["label"] for b in blocks if not b["mood"]]
            raise RuntimeError(f"다음 시간 블록에 무드가 비어있습니다: {', '.join(bad)}")

        mood_to_pid: dict[str, int] = {}
        mood_to_items: dict[str, list[dict]] = {}

        for mood in moods:
            qp = QSqlQuery(self.db)
            qp.prepare("SELECT songdata_playlist_id FROM songdata_playlists WHERE name = ?;")
            qp.addBindValue(mood)
            if not qp.exec():
                raise RuntimeError(qp.lastError().text())
            if not qp.next():
                raise RuntimeError(f"음원 데이터에 '{mood}' 플레이리스트가 존재하지 않습니다.")
            pid = int(qp.value(0))
            mood_to_pid[mood] = pid

            qi = QSqlQuery(self.db)
            qi.prepare(
                "SELECT title, artist, COALESCE(length_text, ''), length_sec, COALESCE(vlink, '') "
                "FROM songdata_playlist_items "
                "WHERE songdata_playlist_id = ? "
                "  AND TRIM(COALESCE(title, '')) <> '' "
                "  AND TRIM(COALESCE(artist, '')) <> '';"
            )
            qi.addBindValue(pid)
            if not qi.exec():
                raise RuntimeError(qi.lastError().text())

            items: list[dict] = []
            while qi.next():
                items.append(
                    {
                        "title": str(qi.value(0)),
                        "artist": str(qi.value(1)),
                        "length_text": (str(qi.value(2)) if qi.value(2) is not None else ""),
                        "length_sec": (int(qi.value(3)) if qi.value(3) is not None else None),
                        "vlink": (str(qi.value(4)) if qi.value(4) is not None else ""),
                    }
                )
            mood_to_items[mood] = items

        # 3) 사전 검증: 각 블록의 요구 곡 수 충족 여부
        for b in blocks:
            mood = b["mood"]
            expected = int(b["expected"])
            if len(mood_to_items[mood]) < expected:
                raise RuntimeError(
                    f"무드 '{mood}'의 곡 개수({len(mood_to_items[mood])})가 "
                    f"시간 블록 '{b['label']}'이 요구하는 곡 개수({expected})보다 적습니다."
                )

        # 4) 트랜잭션으로 재구성 (실패 시 전체 롤백)
        if not self.db.transaction():
            raise RuntimeError(f"DB transaction start failed: {self.db.lastError().text()}")

        try:
            # 기존 플레이리스트 삭제(해당 매장 블록만)
            qd = QSqlQuery(self.db)
            qd.prepare("DELETE FROM current_playlist_items WHERE block_id = ?;")

            for b in blocks:
                qd.bindValue(0, int(b["block_id"]))
                if not qd.exec():
                    raise RuntimeError(qd.lastError().text())

            # 새 플레이리스트 삽입
            qi_ins = QSqlQuery(self.db)
            qi_ins.prepare("INSERT OR REPLACE INTO current_playlist_items(block_id, position, track_id) VALUES (?, ?, ?);")

            for b in blocks:
                block_id = int(b["block_id"])
                mood = b["mood"]
                expected = int(b["expected"])

                sampled = random.sample(mood_to_items[mood], expected)  # 중복 없이 블록 내부에서만 샘플링

                for pos, item in enumerate(sampled, start=1):
                    vlink = self._normalize_songdata_vlink(item.get("vlink"))
                    track_id = self._get_or_create_track_id(
                        title=item["title"],
                        artist=item["artist"],
                        length_text=item.get("length_text", ""),
                        length_sec=item.get("length_sec"),
                        vlink=vlink,
                        sync_vlink=bool(vlink),
                    )

                    qi_ins.bindValue(0, block_id)
                    qi_ins.bindValue(1, int(pos))
                    qi_ins.bindValue(2, int(track_id))
                    if not qi_ins.exec():
                        raise RuntimeError(qi_ins.lastError().text())
            # 마지막 플레이리스트 생성 시각 갱신
            self._touch_store_last_playlist_generated_at(int(store_id))
            
            if not self.db.commit():
                raise RuntimeError(f"DB commit failed: {self.db.lastError().text()}")

        except Exception:
            self.db.rollback()
            raise


    # ---------------------------
    # 매장별 플레이리스트 탭 - YTMusic 저장
    # ---------------------------
    def save_playlist_into_ytmusic_for_current_store(self) -> None:
        """현재 선택된 매장의 플레이리스트(current_playlist_items)를 YTMusic에 신규 플레이리스트로 생성한다."""
        store_id = self.plTabCustomerDropdown.currentData()
        if store_id is None:
            QMessageBox.warning(self, "YTMusic", "먼저 매장을 선택하세요.")
            return

        store_name = (self.plTabCustomerDropdown.currentText() or "").strip()

        # 1) 플레이리스트 이름 입력 다이얼로그 (작업 건너뛰기 / 확인)
        dlg = QDialog(self)
        dlg.setWindowTitle("유튜브 뮤직 추가")
        layout = QVBoxLayout(dlg)
        layout.addWidget(QLabel("생성할 플레이리스트 이름을 입력하세요."))

        name_edit = QLineEdit(dlg)
        name_edit.setPlaceholderText("플레이리스트 이름")
        layout.addWidget(name_edit)

        buttons = QDialogButtonBox(dlg)
        buttons.addButton("작업 건너뛰기", QDialogButtonBox.ButtonRole.RejectRole)
        ok_btn = buttons.addButton("확인", QDialogButtonBox.ButtonRole.AcceptRole)
        try:
            ok_btn.setDefault(True)
        except Exception:
            pass
        buttons.accepted.connect(dlg.accept)
        buttons.rejected.connect(dlg.reject)
        layout.addWidget(buttons)

        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        playlist_title = (name_edit.text() or "").strip()
        if not playlist_title:
            QMessageBox.warning(self, "YTMusic", "플레이리스트 이름이 비어 있습니다.")
            return

        # 2) ytmusicapi 연결 확인
        if not self._try_connect_ytmusic(force=False) or getattr(self, "_ytmusic_client", None) is None:
            QMessageBox.warning(self, "YTMusic", "ytmusicapi 연결이 필요합니다. YTMusic 탭에서 browser.json 연결을 먼저 완료하세요.")
            return

        yt = self._ytmusic_client

        # 3) DB에서 현재 매장 플레이리스트 로드(블록 순서 + 블록 내 position 순)
        q = QSqlQuery(self.db)
        q.prepare(
            "SELECT t.title, t.artist "
            "FROM time_blocks tb "
            "JOIN current_playlist_items c ON c.block_id = tb.block_id "
            "JOIN tracks t ON t.track_id = c.track_id "
            "WHERE tb.store_id = ? "
            "ORDER BY tb.sort_key ASC, c.position ASC;"
        )
        q.addBindValue(int(store_id))
        if not q.exec():
            QMessageBox.critical(self, "YTMusic", q.lastError().text())
            return

        pairs: list[tuple[str, str]] = []
        while q.next():
            pairs.append((str(q.value(0) or ""), str(q.value(1) or "")))

        if not pairs:
            QMessageBox.information(self, "YTMusic", "현재 매장의 플레이리스트가 비어 있습니다.")
            return


        # 4) 백그라운드 스레드에서 YTMusic 작업 실행 (UI 블로킹 방지)
        desc = f"[Verby] {store_name} 플레이리스트에서 생성됨" if store_name else "[Verby] 매장 플레이리스트에서 생성됨"
        chunk_size = int(getattr(self, "_ytmusic_chunk_size_override", _YT_MUSIC_API_CHUNK_SIZE))
        if chunk_size <= 0:
            chunk_size = _YT_MUSIC_API_CHUNK_SIZE
        if getattr(self, "_ytmusic_save_thread", None) is not None:
            QMessageBox.information(self, "YTMusic", "이미 YTMusic 저장 작업이 진행 중입니다.")
            return

        # statusbar progress (busy -> determinate)
        self._status_progress_begin("[YTMusic] 플레이리스트 생성/추가 중...")
        try:
            self.savePlIntoYTMusicButton.setEnabled(False)
        except Exception:
            pass

        worker = _YtMusicSavePlaylistWorker(yt, playlist_title, desc, pairs, chunk_size)
        thread = QThread(self)
        worker.moveToThread(thread)

        self._ytmusic_save_thread = thread
        self._ytmusic_save_worker = worker

        thread.started.connect(worker.run)
        worker.progress.connect(self._on_ytmusic_save_progress)
        worker.log.connect(self._append_ytmusic_log)
        worker.finished.connect(self._on_ytmusic_save_finished)
        worker.failed.connect(self._on_ytmusic_save_failed)

        worker.finished.connect(thread.quit)
        worker.failed.connect(thread.quit)
        thread.finished.connect(worker.deleteLater)
        thread.finished.connect(thread.deleteLater)
        thread.finished.connect(self._on_ytmusic_save_thread_finished)
        thread.start()

    def _get_store_name_by_id(self, store_id: int) -> str:
        q = QSqlQuery(self.db)
        q.prepare("SELECT name FROM stores WHERE store_id = ?;")
        q.addBindValue(int(store_id))
        if not q.exec():
            return ""
        if not q.next():
            return ""
        try:
            return str(q.value(0) or "").strip()
        except Exception:
            return ""


    def _prompt_ytmusic_playlist_title_for_store(self, store_name: str) -> str | None:
        """(모달) 특정 매장에 대해 생성할 YTMusic 플레이리스트 이름을 입력받는다.

        - '작업 건너뛰기' 선택 시 None 반환
        - 이름이 비어 있으면 경고 후 재입력
        """
        title_prefix = f"매장: {store_name}" if (store_name or "").strip() else "매장"
        while True:
            dlg = QDialog(self)
            dlg.setWindowTitle("유튜브 뮤직 추가")
            layout = QVBoxLayout(dlg)
            layout.addWidget(QLabel(f"{title_prefix}\n생성할 플레이리스트 이름을 입력하세요."))

            name_edit = QLineEdit(dlg)
            name_edit.setPlaceholderText("플레이리스트 이름")
            layout.addWidget(name_edit)

            buttons = QDialogButtonBox(dlg)
            buttons.addButton("작업 건너뛰기", QDialogButtonBox.ButtonRole.RejectRole)
            ok_btn = buttons.addButton("확인", QDialogButtonBox.ButtonRole.AcceptRole)
            try:
                ok_btn.setDefault(True)
            except Exception:
                pass
            buttons.accepted.connect(dlg.accept)
            buttons.rejected.connect(dlg.reject)
            layout.addWidget(buttons)

            if dlg.exec() != QDialog.DialogCode.Accepted:
                return None

            playlist_title = (name_edit.text() or "").strip()
            if playlist_title:
                return playlist_title

            QMessageBox.warning(self, "YTMusic", "플레이리스트 이름이 비어 있습니다.")


    def _load_title_artist_pairs_for_store(self, store_id: int) -> list[tuple[str, str]]:
        q = QSqlQuery(self.db)
        q.prepare(
            "SELECT t.title, t.artist "
            "FROM time_blocks tb "
            "JOIN current_playlist_items c ON c.block_id = tb.block_id "
            "JOIN tracks t ON t.track_id = c.track_id "
            "WHERE tb.store_id = ? "
            "ORDER BY tb.sort_key ASC, c.position ASC;"
        )
        q.addBindValue(int(store_id))
        if not q.exec():
            raise RuntimeError(q.lastError().text())

        pairs: list[tuple[str, str]] = []
        while q.next():
            pairs.append((str(q.value(0) or ""), str(q.value(1) or "")))
        return pairs


    def _start_ytmusic_save_worker_for_store(self, store_id: int, store_name: str, playlist_title: str) -> bool:
        """store_id의 current_playlist_items를 YTMusic 플레이리스트로 생성한다.

        - 성공적으로 작업이 시작되면 True, 시작하지 못하면 False
        """
        # 1) ytmusicapi 연결 확인
        if not self._try_connect_ytmusic(force=False) or getattr(self, "_ytmusic_client", None) is None:
            if getattr(self, "_ytmusic_batch_active", False):
                self._append_ytmusic_log("[Batch] ytmusicapi 연결이 필요합니다. browser.json 연결을 먼저 완료하세요.")
                return False
            QMessageBox.warning(self, "YTMusic", "ytmusicapi 연결이 필요합니다. YTMusic 탭에서 browser.json 연결을 먼저 완료하세요.")
            return False

        yt = self._ytmusic_client

        # 2) DB에서 현재 매장 플레이리스트 로드
        try:
            pairs = self._load_title_artist_pairs_for_store(int(store_id))
        except Exception as e:
            if getattr(self, "_ytmusic_batch_active", False):
                self._append_ytmusic_log(f"[Batch] store_id={store_id} 로드 실패: {e}")
                return False
            QMessageBox.critical(self, "YTMusic", str(e))
            return False

        if not pairs:
            if getattr(self, "_ytmusic_batch_active", False):
                self._append_ytmusic_log(f"[Batch] store_id={store_id} 건너뜀: 플레이리스트가 비어 있습니다.")
                return False
            QMessageBox.information(self, "YTMusic", "현재 매장의 플레이리스트가 비어 있습니다.")
            return False

        # 3) 백그라운드 스레드에서 YTMusic 작업 실행 (UI 블로킹 방지)
        desc = f"[Verby] {store_name} 플레이리스트에서 생성됨" if (store_name or "").strip() else "[Verby] 매장 플레이리스트에서 생성됨"
        chunk_size = int(getattr(self, "_ytmusic_chunk_size_override", _YT_MUSIC_API_CHUNK_SIZE))
        if chunk_size <= 0:
            chunk_size = _YT_MUSIC_API_CHUNK_SIZE

        if getattr(self, "_ytmusic_save_thread", None) is not None:
            if getattr(self, "_ytmusic_batch_active", False):
                self._append_ytmusic_log("[Batch] 이미 YTMusic 저장 작업이 진행 중입니다.")
                return False
            QMessageBox.information(self, "YTMusic", "이미 YTMusic 저장 작업이 진행 중입니다.")
            return False

        # statusbar progress (busy -> determinate)
        self._status_progress_begin(f"[YTMusic] 생성/추가 중... ({store_name})")

        try:
            # 사용자가 PlaylistTab에서도 버튼을 누르지 못하게 (재진입 방지)
            self.savePlIntoYTMusicButton.setEnabled(False)
        except Exception:
            pass

        worker = _YtMusicSavePlaylistWorker(yt, playlist_title, desc, pairs, chunk_size)
        thread = QThread(self)
        worker.moveToThread(thread)

        self._ytmusic_save_thread = thread
        self._ytmusic_save_worker = worker

        thread.started.connect(worker.run)
        worker.progress.connect(self._on_ytmusic_save_progress)
        worker.log.connect(self._append_ytmusic_log)
        worker.finished.connect(self._on_ytmusic_save_finished)
        worker.failed.connect(self._on_ytmusic_save_failed)

        worker.finished.connect(thread.quit)
        worker.failed.connect(thread.quit)
        thread.finished.connect(worker.deleteLater)
        thread.finished.connect(thread.deleteLater)
        thread.finished.connect(self._on_ytmusic_save_thread_finished)
        thread.start()
        return True


    def _start_batch_save_playlists_into_ytmusic_for_stores(self, store_ids: list[int]) -> None:
        """선택된 매장들에 대해 YTMusic 플레이리스트를 순차적으로 생성한다."""
        if not store_ids:
            return

        if getattr(self, "_ytmusic_batch_active", False):
            QMessageBox.information(self, "YTMusic", "이미 YTMusic 일괄 저장 작업이 진행 중입니다.")
            return

        # ytmusicapi 연결 확인(초기 1회)
        if not self._try_connect_ytmusic(force=False) or getattr(self, "_ytmusic_client", None) is None:
            QMessageBox.warning(self, "YTMusic", "ytmusicapi 연결이 필요합니다. YTMusic 탭에서 browser.json 연결을 먼저 완료하세요.")
            return

        self._ytmusic_batch_active = True
        self._ytmusic_batch_store_ids = [int(s) for s in store_ids]
        self._ytmusic_batch_index = 0
        self._ytmusic_batch_success = 0
        self._ytmusic_batch_failed = 0
        self._ytmusic_batch_skipped = 0
        self._ytmusic_batch_current_store_id = None
        self._ytmusic_batch_current_store_name = ""
        self._ytmusic_batch_current_title = ""

        self._append_ytmusic_log(f"[Batch] 시작: {len(self._ytmusic_batch_store_ids)}개 매장")
        self._ytmusic_batch_process_next_store()


    def _ytmusic_batch_process_next_store(self) -> None:
        if not getattr(self, "_ytmusic_batch_active", False):
            return

        # 작업이 아직 남아있는데 기존 스레드가 살아있으면 대기
        if getattr(self, "_ytmusic_save_thread", None) is not None:
            return

        store_ids = getattr(self, "_ytmusic_batch_store_ids", [])
        idx = int(getattr(self, "_ytmusic_batch_index", 0))

        while idx < len(store_ids):
            sid = int(store_ids[idx])
            idx += 1
            self._ytmusic_batch_index = idx

            store_name = self._get_store_name_by_id(sid)

            # 플레이리스트 이름 입력(모달)
            playlist_title = self._prompt_ytmusic_playlist_title_for_store(store_name)
            if playlist_title is None:
                self._ytmusic_batch_skipped += 1
                self._append_ytmusic_log(f"[Batch] store_id={sid} 건너뜀(사용자 선택)")
                continue

            self._ytmusic_batch_current_store_id = sid
            self._ytmusic_batch_current_store_name = store_name
            self._ytmusic_batch_current_title = playlist_title

            started = self._start_ytmusic_save_worker_for_store(sid, store_name, playlist_title)
            if started:
                return

            # 시작하지 못한 경우(빈 플레이리스트 등) -> 건너뛰고 다음
            self._ytmusic_batch_skipped += 1

        # 모두 처리 완료
        self._finish_batch_ytmusic_save()


    def _finish_batch_ytmusic_save(self) -> None:
        if not getattr(self, "_ytmusic_batch_active", False):
            return

        total = len(getattr(self, "_ytmusic_batch_store_ids", []))
        success = int(getattr(self, "_ytmusic_batch_success", 0))
        failed = int(getattr(self, "_ytmusic_batch_failed", 0))
        skipped = int(getattr(self, "_ytmusic_batch_skipped", 0))

        self._ytmusic_batch_active = False
        self._ytmusic_batch_store_ids = []
        self._ytmusic_batch_index = 0
        self._ytmusic_batch_current_store_id = None
        self._ytmusic_batch_current_store_name = ""
        self._ytmusic_batch_current_title = ""

        # PlaylistTab 버튼 복구
        try:
            if self.plTabCustomerDropdown.currentData() is not None:
                self.savePlIntoYTMusicButton.setEnabled(True)
        except Exception:
            pass

        self._status_progress_end("[YTMusic] 일괄 작업 완료")
        QMessageBox.information(
            self,
            "YTMusic",
            f"YTMusic 일괄 생성 완료\n\n총 대상: {total}개\n성공: {success}개\n실패: {failed}개\n건너뜀: {skipped}개",
        )


    def _status_progress_begin(self, msg: str) -> None:
        try:
            self._statusbar_prev_message = self.statusbar.currentMessage()
        except Exception:
            self._statusbar_prev_message = ""

        try:
            # indeterminate(바쁜 상태) -> 이후 progress 시그널에서 determinate로 전환
            self._status_progress_bar.setRange(0, 0)
            self._status_progress_bar.setValue(0)
            self._status_progress_bar.setFormat("%p%")
            self._status_progress_bar.setVisible(True)
        except Exception:
            pass

        try:
            self.statusbar.showMessage(msg)
        except Exception:
            pass

    def _status_progress_end(self, msg: str | None = None) -> None:
        try:
            self._status_progress_bar.setVisible(False)
        except Exception:
            pass

        try:
            if msg is not None:
                self.statusbar.showMessage(msg)
            elif self._statusbar_prev_message:
                self.statusbar.showMessage(self._statusbar_prev_message)
            else:
                self.statusbar.clearMessage()
        except Exception:
            pass

    def _on_ytmusic_save_progress(self, current: int, total: int, msg: str) -> None:
        try:
            if total <= 0:
                self._status_progress_bar.setRange(0, 0)
                self._status_progress_bar.setValue(0)
            else:
                self._status_progress_bar.setRange(0, int(total))
                v = int(current)
                if v < 0:
                    v = 0
                if v > int(total):
                    v = int(total)
                self._status_progress_bar.setValue(v)
            self._status_progress_bar.setFormat("%v/%m")
            self._status_progress_bar.setVisible(True)
        except Exception:
            pass

        try:
            self.statusbar.showMessage(msg)
        except Exception:
            pass

    def _on_ytmusic_save_finished(self, playlist_title: str, added: int, missing_count: int, found_count: int, final_chunk_size: int) -> None:
        # override 저장(후속 요청 안정화)
        try:
            if int(final_chunk_size) > 0:
                setattr(self, "_ytmusic_chunk_size_override", int(final_chunk_size))
        except Exception:
            pass

        self._status_progress_end(f"[YTMusic] 완료: {playlist_title}")
        try:
            if self.plTabCustomerDropdown.currentData() is not None:
                self.savePlIntoYTMusicButton.setEnabled(True)
        except Exception:
            pass

        is_batch = bool(getattr(self, "_ytmusic_batch_active", False))

        if int(found_count) <= 0:
            if is_batch:
                sid = getattr(self, "_ytmusic_batch_current_store_id", None)
                sname = getattr(self, "_ytmusic_batch_current_store_name", "")
                title = getattr(self, "_ytmusic_batch_current_title", "")
                self._ytmusic_batch_failed += 1
                self._append_ytmusic_log(
                    f"[Batch] 실패: store_id={sid} {sname} -> {title} "
                    "(검색 매칭 실패: 플레이리스트는 생성되었으나 곡은 추가되지 않았습니다.)"
                )
                return

            QMessageBox.warning(
                self,
                "YTMusic",
                "YTMusic에서 추가할 곡을 찾지 못했습니다. (검색 매칭 실패)\n플레이리스트는 생성되었으나 곡은 추가되지 않았습니다.",
            )
            return

        msg = f"플레이리스트 생성 완료: {playlist_title}\n추가된 곡: {int(added)}곡"
        if int(missing_count) > 0:
            msg += f"\n매칭 실패: {int(missing_count)}곡 (일부 곡은 누락될 수 있습니다.)"

        if is_batch:
            sid = getattr(self, "_ytmusic_batch_current_store_id", None)
            sname = getattr(self, "_ytmusic_batch_current_store_name", "")
            title = getattr(self, "_ytmusic_batch_current_title", "")
            self._ytmusic_batch_success += 1
            self._append_ytmusic_log(
                f"[Batch] 성공: store_id={sid} {sname} -> {title} "
                f"(added={int(added)}, missing={int(missing_count)})"
            )
            return

        QMessageBox.information(self, "YTMusic", msg)

    def _on_ytmusic_save_failed(self, reason: str) -> None:
        self._status_progress_end("[YTMusic] 실패")
        try:
            if self.plTabCustomerDropdown.currentData() is not None:
                self.savePlIntoYTMusicButton.setEnabled(True)
        except Exception:
            pass
        # (Batch) 일괄 작업 중에는 매장별 오류 메시지박스를 띄우지 않고 계속 진행한다.
        if getattr(self, "_ytmusic_batch_active", False):
            sid = getattr(self, "_ytmusic_batch_current_store_id", None)
            sname = getattr(self, "_ytmusic_batch_current_store_name", "")
            title = getattr(self, "_ytmusic_batch_current_title", "")
            self._ytmusic_batch_failed += 1
            self._append_ytmusic_log(f"[Batch] 실패: store_id={sid} {sname} -> {title} ({reason})")
            return
        QMessageBox.critical(self, "YTMusic", str(reason))

    def _on_ytmusic_save_thread_finished(self) -> None:
        # 스레드/워커 레퍼런스 정리
        self._ytmusic_save_thread = None
        self._ytmusic_save_worker = None

        # (Batch) 다음 매장 작업을 이어서 진행
        if getattr(self, "_ytmusic_batch_active", False):
            QTimer.singleShot(0, self._ytmusic_batch_process_next_store)



    # ---------------------------
    # 매장별 플레이리스트 탭 - 편집 저장
    # ---------------------------
    def save_edited_playlist_changes(self) -> bool:
        store_id = self.plTabCustomerDropdown.currentData()
        if store_id is None:
            return False

        # 변경된 내용을 DB로 커밋
        try:
            self._commit_playlist_model_to_db(int(store_id))
            self._playlist_dirty = False
            self.saveEditedPlIntoCustomerButton.setEnabled(False)
            self._load_customer_playlist(int(store_id))
            self.store_model.select()
            QMessageBox.information(self, "완료", "수정사항이 저장되었습니다.")
            return True
        except Exception as e:
            QMessageBox.critical(self, "Save Error", str(e))
            return False

    def _commit_playlist_model_to_db(self, store_id:int) -> None:
        """현재 customer_playlist_model의 내용을 tracks/current_playlist_items에 반영."""
        if not self.db.transaction():
            raise RuntimeError(f"DB transaction start failed: {self.db.lastError().text()}")

        try:
            # row 단위로 (block_id, position) 매핑하여 upsert
            for r in range(self.customer_playlist_model.rowCount()):
                it0 = self.customer_playlist_model.item(r, 0)
                if it0 is None:
                    continue

                block_id = it0.data(CustomerPlaylistModel.ROLE_BLOCK_ID)
                position = it0.data(CustomerPlaylistModel.ROLE_POSITION)
                if block_id is None or position is None:
                    continue

                title = (self.customer_playlist_model.item(r, 1).text() if self.customer_playlist_model.item(r, 1) else "").strip()
                artist = (self.customer_playlist_model.item(r, 2).text() if self.customer_playlist_model.item(r, 2) else "").strip()
                length_text = (self.customer_playlist_model.item(r, 3).text() if self.customer_playlist_model.item(r, 3) else "").strip()
                vlink = (self.customer_playlist_model.item(r, 4).text() if self.customer_playlist_model.item(r, 4) else "").strip()
                
                # 빈 행(제목/가수/길이/vlink 모두 빈 값)이면 해당 슬롯 삭제로 처리
                if not title and not artist and not length_text and not vlink:
                    qd = QSqlQuery(self.db)
                    qd.prepare("DELETE FROM current_playlist_items WHERE block_id = ? AND position = ?;")
                    qd.addBindValue(int(block_id))
                    qd.addBindValue(int(position))
                    if not qd.exec():
                        raise RuntimeError(qd.lastError().text())
                    continue

                # 최소 검증: 제목/가수는 필수
                if not title or not artist:
                    raise RuntimeError(f"{r+1}행: 제목/가수는 필수입니다. (빈 행으로 삭제하거나, 둘 다 입력하세요.)")

                length_norm = (length_text if length_text else "")
                length_sec = self._parse_length_text_to_sec(length_norm)

                track_id = self._get_or_create_track_id(
                    title=title,
                    artist=artist,
                    length_text=length_norm,
                    length_sec=length_sec,
                    vlink=(vlink if vlink else None),
                    sync_vlink=bool(vlink),                    
                )

                qu = QSqlQuery(self.db)
                qu.prepare("INSERT OR REPLACE INTO current_playlist_items(block_id, position, track_id) VALUES (?, ?, ?);")
                qu.addBindValue(int(block_id))
                qu.addBindValue(int(position))
                qu.addBindValue(int(track_id))
                if not qu.exec():
                    raise RuntimeError(qu.lastError().text())
            self._touch_store_last_playlist_generated_at(int(store_id))
            
            if not self.db.commit():
                raise RuntimeError(f"DB commit failed: {self.db.lastError().text()}")

        except Exception:
            self.db.rollback()
            raise

    def _get_or_create_track_id(
        self,
        title: str,
        artist: str,
        length_text: str,
        length_sec: int | None,
        vlink: str | None = None,
        *,
        sync_vlink: bool = False,
    ):
        """tracks에 (title,artist,length_text) 기준으로 upsert 후 track_id 반환."""
        t = (title or "").strip()
        a = (artist or "").strip()
        l = (length_text or "").strip()
        v = (str(vlink).strip() if vlink is not None else "")
        v = v if v else None

        if not t or not a:
            raise ValueError("track title/artist는 비어있을 수 없습니다.")

        # 1) insert or ignore
        qi = QSqlQuery(self.db)
        qi.prepare("INSERT OR IGNORE INTO tracks(title, artist, length_text, length_sec, vlink) VALUES (?, ?, ?, ?, ?);")
        qi.addBindValue(t)
        qi.addBindValue(a)
        qi.addBindValue(l)
        qi.addBindValue(int(length_sec) if length_sec is not None else None)
        qi.addBindValue(v if sync_vlink else None)
        if not qi.exec():
            raise RuntimeError(qi.lastError().text())

        # 2) length_sec 보강(옵션): 기존 row가 있고 length_sec가 NULL인데 신규 값이 있으면 업데이트
        if length_sec is not None:
            qu = QSqlQuery(self.db)
            qu.prepare(
                "UPDATE tracks SET length_sec = ? "
                "WHERE title = ? AND artist = ? AND length_text = ? AND length_sec IS NULL;"
            )
            qu.addBindValue(int(length_sec))
            qu.addBindValue(t)
            qu.addBindValue(a)
            qu.addBindValue(l)
            if not qu.exec():
                raise RuntimeError(qu.lastError().text())

        # 3) vlink 동기화(요청된 경우에만)
        if sync_vlink:
            qu = QSqlQuery(self.db)
            qu.prepare(
                "UPDATE tracks SET vlink = ? "
                "WHERE title = ? AND artist = ? AND length_text = ?;"
            )
            qu.addBindValue(v)
            qu.addBindValue(t)
            qu.addBindValue(a)
            qu.addBindValue(l)
            if not qu.exec():
                raise RuntimeError(qu.lastError().text())

        # 4) select id
        qs = QSqlQuery(self.db)
        qs.prepare("SELECT track_id FROM tracks WHERE title = ? AND artist = ? AND length_text = ?;")
        qs.addBindValue(t)
        qs.addBindValue(a)
        qs.addBindValue(l)
        if not qs.exec():
            raise RuntimeError(qs.lastError().text())
        if not qs.next():
            raise RuntimeError("track_id 조회에 실패했습니다. (tracks 테이블을 확인하세요.)")
        return int(qs.value(0))


    # ---------------------------
    # 음원 불러오기(SongData) 탭 - setup
    # ---------------------------
    def _setup_songdata_tab(self):
        # 진행도 바(동적 추가): tableView 아래, 버튼 위
        self.songdataProgress = QProgressBar()
        self.songdataProgress.setRange(0, 100)
        self.songdataProgress.setValue(0)
        self.songdataProgress.setVisible(False)
        self.verticalLayout_4.insertWidget(1, self.songdataProgress)

        self._songdata_null_vlink_key = "__SONGDATA_NULL_VLINK__"
        self._songdata_loading_guard = False
        
        # SongData 탭은 일반 플레이리스트 뷰(5열)와
        # 'vlink = NULL인 행 (추가요망)' 전용 뷰(6열)를 같은 테이블에서 전환한다.
        self.songdata_items_model = SongDataTableModel(self)
        self.tableView.setModel(self.songdata_items_model)
        self.tableView.setSortingEnabled(False)
        self.tableView.setEditTriggers(QAbstractItemView.EditTrigger.AllEditTriggers)
        self.tableView.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        self.tableView.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        try:
            self.tableView.horizontalHeader().setStretchLastSection(True)
        except Exception:
            pass

        self._songdata_cp_filter = TSVCopyPasteFilter(
            self.tableView,
            self._paste_into_songdata_table,
            lambda: self._copy_table_selection_to_clipboard(self.tableView, self.songdata_items_model),
        )
        self.tableView.installEventFilter(self._songdata_cp_filter)

        self._songdata_delete_filter = PutTableDeleteClearFilter(
            self.tableView,
            self._clear_songdata_selection,
        )
        self.tableView.installEventFilter(self._songdata_delete_filter)

        self._songdata_rowadd_filter = PutTableRowAddFilter(
            self.tableView,
            self._songdata_add_row_interactive,
        )
        self.tableView.installEventFilter(self._songdata_rowadd_filter)
        self.tableView.viewport().installEventFilter(self._songdata_rowadd_filter)


        self.songdata_items_model.itemChanged.connect(self._on_songdata_item_changed)


        # UI 시그널
        self.importXlsxButton.clicked.connect(self.import_songdata_xlsx)
        
        self.exportXlsxButton = QPushButton("Xlsx 추출")
        self.horizontalLayout_9.insertWidget(self.horizontalLayout_9.indexOf(self.importXlsxButton) + 1, self.exportXlsxButton)
        self.exportXlsxButton.clicked.connect(self.export_songdata_xlsx)        
        
        self.dataDropdown.currentIndexChanged.connect(self._on_songdata_selected)
        self.saveSongdataButton.clicked.connect(self.save_songdata_changes)

        self.saveSongdataButton.setEnabled(True)
        self.saveSongdataButton.setToolTip("SongData 편집 내용을 DB에 저장합니다.")
        self.exportXlsxButton.setToolTip("현재 DB에 저장된 SongData를 분석된 xlsx 서식 규칙에 맞추어 추출합니다.")
        
        self._set_songdata_headers(is_null_vlink_view=False)
        self.refresh_songdata_dropdown(keep_current=False)

    def _set_songdata_headers(self, *, is_null_vlink_view: bool) -> None:
        self.songdata_items_model.clear()
        if is_null_vlink_view:
            self.songdata_items_model.setColumnCount(6)
            self.songdata_items_model.setHorizontalHeaderLabels(["인덱스", "데이터 플레이리스트", "제목", "가수", "시간", "vlink"])
        else:
            self.songdata_items_model.setColumnCount(5)
            self.songdata_items_model.setHorizontalHeaderLabels(["인덱스", "제목", "가수", "시간", "vlink"])

    def _songdata_current_is_null_vlink_view(self) -> bool:
        return self.dataDropdown.currentData() == self._songdata_null_vlink_key

    def _songdata_column_count(self) -> int:
        return 6 if self._songdata_current_is_null_vlink_view() else 5

    def _songdata_new_item(self, text: str, *, item_id: int | None, playlist_id: int | None) -> QStandardItem:
        it = QStandardItem(text or "")
        it.setData(item_id, SongDataTableModel.ROLE_ITEM_ID)
        it.setData(playlist_id, SongDataTableModel.ROLE_PLAYLIST_ID)
        return it

    def _songdata_append_row(
        self,
        *,
        idx_text: str,
        title: str,
        artist: str,
        length_text: str,
        vlink: str,
        item_id: int | None,
        playlist_id: int | None,
        playlist_name: str | None = None,
    ) -> None:
        row = []
        row.append(self._songdata_new_item(idx_text, item_id=item_id, playlist_id=playlist_id))
        if self._songdata_current_is_null_vlink_view():
            it_playlist = self._songdata_new_item(playlist_name or "", item_id=item_id, playlist_id=playlist_id)
            it_playlist.setFlags(it_playlist.flags() & ~Qt.ItemFlag.ItemIsEditable)
            row.append(it_playlist)
        row.append(self._songdata_new_item(title, item_id=item_id, playlist_id=playlist_id))
        row.append(self._songdata_new_item(artist, item_id=item_id, playlist_id=playlist_id))
        row.append(self._songdata_new_item(length_text, item_id=item_id, playlist_id=playlist_id))
        row.append(self._songdata_new_item(vlink, item_id=item_id, playlist_id=playlist_id))
        self.songdata_items_model.appendRow(row)

    def _songdata_insert_blank_row(self, row: int) -> None:
        self.songdata_items_model.insertRow(row)
        for c in range(self._songdata_column_count()):
            self.songdata_items_model.setItem(row, c, self._songdata_new_item("", item_id=None, playlist_id=self.dataDropdown.currentData() if not self._songdata_current_is_null_vlink_view() else None))

    def _songdata_add_row_interactive(self, force_new: bool = False) -> None:
        if self._songdata_current_is_null_vlink_view():
            return

        model = self.songdata_items_model
        if model.rowCount() <= 0:
            row = 0
            self._songdata_loading_guard = True
            try:
                self._songdata_insert_blank_row(row)
            finally:
                self._songdata_loading_guard = False
        elif (not force_new) and self._is_songdata_row_empty(model.rowCount() - 1):
            row = model.rowCount() - 1
        else:
            row = model.rowCount()
            self._songdata_loading_guard = True
            try:
                self._songdata_insert_blank_row(row)
            finally:
                self._songdata_loading_guard = False

        idx = model.index(row, 0)
        self.tableView.setCurrentIndex(idx)
        self.tableView.scrollTo(idx)
        self.tableView.edit(idx)



    def _is_songdata_row_empty(self, row: int) -> bool:
        if row < 0 or row >= self.songdata_items_model.rowCount():
            return True

        for c in range(self.songdata_items_model.columnCount()):
            if self._songdata_current_is_null_vlink_view() and c == 1:
                continue
            it = self.songdata_items_model.item(row, c)
            if (it.text() if it is not None else "").strip():
                return False
        return True

    def _ensure_songdata_trailing_blank_row(self) -> None:
        if self._songdata_current_is_null_vlink_view():
            return

        if self.songdata_items_model.rowCount() == 0:
            self._songdata_loading_guard = True
            try:
                self._songdata_insert_blank_row(0)
            finally:
                self._songdata_loading_guard = False
            return

        if not self._is_songdata_row_empty(self.songdata_items_model.rowCount() - 1):
            self._songdata_loading_guard = True
            try:
                self._songdata_insert_blank_row(self.songdata_items_model.rowCount())
            finally:
                self._songdata_loading_guard = False

    def _on_songdata_item_changed(self, _item: QStandardItem) -> None:
        if self._songdata_loading_guard:
            return
        self._ensure_songdata_trailing_blank_row()

    def _clear_songdata_selection(self) -> None:
        sel = self.tableView.selectionModel()
        if sel is None or not sel.hasSelection():
            return

        indexes = [i for i in sel.selectedIndexes() if i.isValid()]
        if not indexes:
            return

        self._songdata_loading_guard = True
        try:
            for idx in indexes:
                if self._songdata_current_is_null_vlink_view() and idx.column() == 1:
                    continue
                it = self.songdata_items_model.item(idx.row(), idx.column())
                if it is None:
                    it = self._songdata_new_item("", item_id=None, playlist_id=None)
                    self.songdata_items_model.setItem(idx.row(), idx.column(), it)
                else:
                    it.setText("")
        finally:
            self._songdata_loading_guard = False

        self._ensure_songdata_trailing_blank_row()

    def _paste_into_songdata_table(self) -> None:
        raw = (QApplication.clipboard().text() or "").strip("\n\r")
        if not raw.strip():
            return

        rows = [r.split("\t") for r in raw.splitlines()]
        if not rows:
            return

        # 헤더 자동 스킵
        if self._songdata_current_is_null_vlink_view():
            if rows and len(rows[0]) >= 3:
                h0 = (rows[0][0] or "").strip()
                h1 = (rows[0][1] or "").strip()
                h2 = (rows[0][2] or "").strip()
                if h0 == "인덱스" and h1 == "데이터 플레이리스트" and h2 == "제목":
                    rows = rows[1:]
        else:
            if rows and len(rows[0]) >= 2:
                h0 = (rows[0][0] or "").strip()
                h1 = (rows[0][1] or "").strip()
                if h0 == "인덱스" and h1 == "제목":
                    rows = rows[1:]

        if not rows:
            return

        sel = self.tableView.selectionModel()
        if sel and sel.hasSelection():
            start = sel.selectedIndexes()[0]
            sr, sc = start.row(), start.column()
        else:
            sr, sc = 0, 0

        if self._songdata_current_is_null_vlink_view() and sc == 1:
            sc = 2

        self._songdata_loading_guard = True
        try:
            for r_off, row in enumerate(rows):
                tr = sr + r_off
                while tr >= self.songdata_items_model.rowCount():
                    if self._songdata_current_is_null_vlink_view():
                        break
                    self._songdata_insert_blank_row(self.songdata_items_model.rowCount())

                if tr >= self.songdata_items_model.rowCount():
                    break

                for c_off, value in enumerate(row):
                    tc = sc + c_off
                    if tc >= self.songdata_items_model.columnCount():
                        break
                    if self._songdata_current_is_null_vlink_view() and tc == 1:
                        continue
                    it = self.songdata_items_model.item(tr, tc)
                    if it is None:
                        it = self._songdata_new_item("", item_id=None, playlist_id=None)
                        self.songdata_items_model.setItem(tr, tc, it)
                    it.setText((value or "").strip())
        finally:
            self._songdata_loading_guard = False

        self._ensure_songdata_trailing_blank_row()

    # ---------------------------
    # 음원 불러오기(SongData) 탭 - dropdown / load
    # ---------------------------
    def refresh_songdata_dropdown(self, keep_current: bool = True):
        prev_id = self.dataDropdown.currentData() if keep_current else None

        self.dataDropdown.blockSignals(True)
        try:
            self.dataDropdown.clear()

            q = QSqlQuery(self.db)
            if not q.exec("SELECT songdata_playlist_id, name FROM songdata_playlists ORDER BY name;"):
                raise RuntimeError(q.lastError().text())

            while q.next():
                pid = int(q.value(0))
                name = str(q.value(1))
                self.dataDropdown.addItem(name, pid)

            self.dataDropdown.addItem("vlink = NULL인 행 (추가요망)", self._songdata_null_vlink_key)

            if prev_id is not None:
                i = self.dataDropdown.findData(prev_id)
                if i >= 0:
                    self.dataDropdown.setCurrentIndex(i)
        finally:
            self.dataDropdown.blockSignals(False)

        self._on_songdata_selected()

    def _on_songdata_selected(self):
        pid = self.dataDropdown.currentData()
        if pid is None:
            self._songdata_loading_guard = True
            try:
                self._set_songdata_headers(is_null_vlink_view=False)
            finally:
                self._songdata_loading_guard = False
            return

        try:
            if pid == self._songdata_null_vlink_key:
                self._load_songdata_null_vlink_rows()
            else:
                self._load_songdata_playlist_rows(int(pid))
        except Exception as e:
            QMessageBox.critical(self, "SongData Load Error", str(e))

    def _load_songdata_playlist_rows(self, songdata_playlist_id: int) -> None:
        self._songdata_loading_guard = True
        try:
            self._set_songdata_headers(is_null_vlink_view=False)

            q = QSqlQuery(self.db)
            q.prepare(
                "SELECT item_id, songdata_playlist_id, COALESCE(idx_text, ''), COALESCE(title, ''), "
                "       COALESCE(artist, ''), COALESCE(length_text, ''), COALESCE(vlink, '') "
                "FROM songdata_playlist_items "
                "WHERE songdata_playlist_id = ? "
                "ORDER BY position ASC, item_id ASC;"
            )
            q.addBindValue(int(songdata_playlist_id))
            if not q.exec():
                raise RuntimeError(q.lastError().text())

            while q.next():
                self._songdata_append_row(
                    idx_text=str(q.value(2) or ""),
                    title=str(q.value(3) or ""),
                    artist=str(q.value(4) or ""),
                    length_text=str(q.value(5) or ""),
                    vlink=str(q.value(6) or ""),
                    item_id=int(q.value(0)) if q.value(0) is not None else None,
                    playlist_id=int(q.value(1)) if q.value(1) is not None else None,
                )
        finally:
            self._songdata_loading_guard = False

        self._ensure_songdata_trailing_blank_row()
        try:
            self.tableView.resizeColumnsToContents()
        except Exception:
            pass

    def _load_songdata_null_vlink_rows(self) -> None:
        self._songdata_loading_guard = True
        try:
            self._set_songdata_headers(is_null_vlink_view=True)

            q = QSqlQuery(self.db)
            q.prepare(
                "SELECT spi.item_id, spi.songdata_playlist_id, COALESCE(spi.idx_text, ''), sp.name, "
                "       COALESCE(spi.title, ''), COALESCE(spi.artist, ''), COALESCE(spi.length_text, ''), COALESCE(spi.vlink, '') "
                "FROM songdata_playlist_items spi "
                "JOIN songdata_playlists sp ON sp.songdata_playlist_id = spi.songdata_playlist_id "
                "WHERE TRIM(COALESCE(spi.vlink, '')) = '' "
                "ORDER BY sp.name COLLATE NOCASE ASC, spi.position ASC, spi.item_id ASC;"
            )
            if not q.exec():
                raise RuntimeError(q.lastError().text())

            while q.next():
                self._songdata_append_row(
                    idx_text=str(q.value(2) or ""),
                    title=str(q.value(4) or ""),
                    artist=str(q.value(5) or ""),
                    length_text=str(q.value(6) or ""),
                    vlink=str(q.value(7) or ""),
                    item_id=int(q.value(0)) if q.value(0) is not None else None,
                    playlist_id=int(q.value(1)) if q.value(1) is not None else None,
                    playlist_name=str(q.value(3) or ""),
                )
        finally:
            self._songdata_loading_guard = False

        try:
            self.tableView.resizeColumnsToContents()
        except Exception:
            pass

    def _songdata_model_text(self, row: int, col: int) -> str:
        it = self.songdata_items_model.item(row, col)
        return (it.text() if it is not None else "").strip()

    @staticmethod
    def _normalize_songdata_vlink(vlink: str | None) -> str | None:
        s = (str(vlink).strip() if vlink is not None else "")
        return s if s else None

    def _sync_songdata_tracks_to_master(self) -> None:
        """songdata_playlist_items의 (title, artist, length_text, vlink)를 tracks에 반영한다.

        - blank row는 제외한다.
        - 같은 곡이 여러 플레이리스트에 있으면, 비어있지 않은 vlink 중 하나를 tracks.vlink에 반영한다.
        """
        q = QSqlQuery(self.db)
        q.prepare(
            "SELECT title, artist, COALESCE(length_text, ''), MAX(length_sec), "
            "       MAX(CASE WHEN TRIM(COALESCE(vlink, '')) <> '' THEN TRIM(vlink) ELSE NULL END) "
            "FROM songdata_playlist_items "
            "WHERE TRIM(COALESCE(title, '')) <> '' "
            "  AND TRIM(COALESCE(artist, '')) <> '' "
            "GROUP BY title, artist, COALESCE(length_text, '');"
        )
        if not q.exec():
            raise RuntimeError(q.lastError().text())

        while q.next():
            self._get_or_create_track_id(
                title=str(q.value(0) or ""),
                artist=str(q.value(1) or ""),
                length_text=str(q.value(2) or ""),
                length_sec=int(q.value(3)) if q.value(3) is not None else None,
                vlink=self._normalize_songdata_vlink(q.value(4)),
                sync_vlink=True,
            )

    def save_songdata_changes(self) -> None:
        current = self.dataDropdown.currentData()
        if current is None:
            QMessageBox.information(self, "SongData", "저장할 데이터가 없습니다.")
            return

        try:
            if self._songdata_current_is_null_vlink_view():
                self._save_songdata_null_vlink_changes()
            else:
                self._save_songdata_playlist_changes(int(current))

            self._on_songdata_selected()
            QMessageBox.information(self, "SongData", "저장이 완료되었습니다.")
        except Exception as e:
            QMessageBox.critical(self, "SongData Save Error", str(e))

    def _save_songdata_playlist_changes(self, songdata_playlist_id: int) -> None:
        rows_to_save: list[dict] = []

        last_row = self.songdata_items_model.rowCount() - 1
        for r in range(self.songdata_items_model.rowCount()):
            # 편집 편의를 위한 마지막 trailing blank row는 저장하지 않는다.
            if r == last_row and self._is_songdata_row_empty(r):
                continue

            idx_text = self._songdata_model_text(r, 0)
            title = self._songdata_model_text(r, 1)
            artist = self._songdata_model_text(r, 2)
            length_text = self._songdata_model_text(r, 3)
            vlink = self._normalize_songdata_vlink(self._songdata_model_text(r, 4))

            rows_to_save.append(
                {
                    "idx_text": idx_text,
                    "title": title,
                    "artist": artist,
                    "length_text": length_text,
                    "length_sec": self._parse_length_text_to_sec(length_text),
                    "vlink": vlink,
                }
            )

        if not self.db.transaction():
            raise RuntimeError(f"DB transaction start failed: {self.db.lastError().text()}")

        try:
            qd = QSqlQuery(self.db)
            qd.prepare("DELETE FROM songdata_playlist_items WHERE songdata_playlist_id = ?;")
            qd.addBindValue(int(songdata_playlist_id))
            if not qd.exec():
                raise RuntimeError(qd.lastError().text())

            qi = QSqlQuery(self.db)
            qi.prepare(
                "INSERT INTO songdata_playlist_items(songdata_playlist_id, position, idx_text, title, artist, length_text, length_sec, vlink) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?);"
            )

            for pos, row in enumerate(rows_to_save, start=1):
                qi.addBindValue(int(songdata_playlist_id))
                qi.addBindValue(int(pos))
                qi.addBindValue(row["idx_text"])
                qi.addBindValue(row["title"])
                qi.addBindValue(row["artist"])
                qi.addBindValue(row["length_text"])
                qi.addBindValue(row["length_sec"])
                qi.addBindValue(row["vlink"])
                if not qi.exec():
                    raise RuntimeError(qi.lastError().text())

            self._sync_songdata_tracks_to_master()

            if not self.db.commit():
                raise RuntimeError(f"DB commit failed: {self.db.lastError().text()}")
        except Exception:
            self.db.rollback()
            raise

    def _save_songdata_null_vlink_changes(self) -> None:
        if not self.db.transaction():
            raise RuntimeError(f"DB transaction start failed: {self.db.lastError().text()}")

        try:
            qu = QSqlQuery(self.db)
            qu.prepare(
                "UPDATE songdata_playlist_items "
                "SET idx_text = ?, title = ?, artist = ?, length_text = ?, length_sec = ?, vlink = ? "
                "WHERE item_id = ?;"
            )

            for r in range(self.songdata_items_model.rowCount()):
                item_id = self.songdata_items_model.item(r, 0).data(SongDataTableModel.ROLE_ITEM_ID)
                if item_id is None:
                    continue

                idx_text = self._songdata_model_text(r, 0)
                title = self._songdata_model_text(r, 2)
                artist = self._songdata_model_text(r, 3)
                length_text = self._songdata_model_text(r, 4)
                vlink = self._normalize_songdata_vlink(self._songdata_model_text(r, 5))

                qu.addBindValue(idx_text)
                qu.addBindValue(title)
                qu.addBindValue(artist)
                qu.addBindValue(length_text)
                qu.addBindValue(self._parse_length_text_to_sec(length_text))
                qu.addBindValue(vlink)
                qu.addBindValue(int(item_id))
                if not qu.exec():
                    raise RuntimeError(qu.lastError().text())

            self._sync_songdata_tracks_to_master()

            if not self.db.commit():
                raise RuntimeError(f"DB commit failed: {self.db.lastError().text()}")
        except Exception:
            self.db.rollback()
            raise

    # ---------------------------
    # 음원 불러오기(SongData) 탭 - Import
    # ---------------------------
    def import_songdata_xlsx(self):
        path, _ = QFileDialog.getOpenFileName(
            self,
            "음원 데이터 xlsx 선택",
            "",
            "Excel Files (*.xlsx);;All Files (*)",
        )
        if not path:
            return

        buttons = QMessageBox.StandardButton.Ok | QMessageBox.StandardButton.Cancel
        choice = QMessageBox.question(
            self,
            "Import 확인",
            "기존에 저장된 음원 데이터는 모두 삭제되고, 선택한 xlsx의 내용으로 새로 저장됩니다. 계속할까요?",
            buttons,
        )
        if choice != QMessageBox.StandardButton.Ok:
            return

        try:
            playlists = self._parse_songdata_xlsx(path)
            if not playlists:
                QMessageBox.information(self, "Import", "xlsx에서 유효한 플레이리스트를 찾지 못했습니다.")
                return

            # UI 잠금 + 진행도 표시
            self.importXlsxButton.setEnabled(False)
            self.dataDropdown.setEnabled(False)
            self.songdataProgress.setVisible(True)
            self.songdataProgress.setValue(0)
            QApplication.processEvents()

            self._replace_songdata_in_db(playlists)

            # 로딩 갱신
            self.refresh_songdata_dropdown(keep_current=False)
            QMessageBox.information(self, "Import", "음원 데이터 Import가 완료되었습니다.")
        except Exception as e:
            QMessageBox.critical(self, "Import Error", str(e))
        finally:
            self.importXlsxButton.setEnabled(True)
            self.dataDropdown.setEnabled(True)
            self.songdataProgress.setVisible(False)
            self.songdataProgress.setValue(0)


    def export_songdata_xlsx(self) -> None:
        default_name = "[인디피] 플레이리스트 정리 시트_유튜브링크추가_최종_export.xlsx"
        out_name, ok = QInputDialog.getText(
            self,
            "음원 데이터 xlsx 저장",
            "저장할 파일명을 입력하세요 (.xlsx):",
            text=default_name,
        )
        if not ok:
            return

        out_name = (out_name or "").strip()
        if not out_name:
            return

        out_path = Path(out_name)
        if out_path.suffix.lower() != ".xlsx":
            out_path = out_path.with_suffix(".xlsx")
        if not out_path.is_absolute():
            out_path = Path.cwd() / out_path

        try:
            out_path.parent.mkdir(parents=True, exist_ok=True)
        except Exception:
            pass

        try:
            self._export_songdata_xlsx_to_path(str(out_path))
            QMessageBox.information(self, "SongData Export", f"xlsx 추출이 완료되었습니다.\n{out_path}")
        except Exception as e:
            QMessageBox.critical(self, "SongData Export Error", str(e))

    @staticmethod
    def _songdata_export_block_widths() -> list[tuple[float, float, float, float, float]]:
        return [
            (9.44140625, 25.88671875, 25.0, 13.0, 13.0),
            (13.0, 25.21875, 27.77734375, 12.44140625, 13.0),
            (13.0, 27.44140625, 24.33203125, 22.21875, 13.0),
            (13.0, 26.0, 22.21875, 17.109375, 13.0),
            (13.0, 23.21875, 25.109375, 13.0, 13.0),
            (13.0, 25.6640625, 19.77734375, 21.0, 13.0),
            (13.0, 20.77734375, 17.88671875, 13.0, 13.0),
            (13.0, 23.33203125, 18.109375, 13.0, 13.0),
            (13.0, 17.33203125, 23.6640625, 13.0, 13.0),
            (13.0, 21.0, 20.33203125, 13.0, 13.0),
            (13.0, 20.0, 21.44140625, 13.0, 13.0),
            (13.0, 19.33203125, 20.21875, 13.0, 13.0),
            (13.0, 22.44140625, 21.109375, 13.0, 13.0),
            (13.0, 20.77734375, 20.44140625, 13.0, 13.0),
            (13.0, 16.33203125, 18.0, 18.6640625, 13.0),
            (13.0, 16.88671875, 17.33203125, 17.88671875, 13.0),
            (13.0, 15.77734375, 26.21875, 15.0, 13.0),
        ] + [(13.0, 17.0, 18.44140625, 16.6640625, 13.0)] * 8

    @staticmethod
    def _songdata_export_max_rows() -> int:
        return 1000

    def _songdata_export_styles(self) -> dict[str, object]:
        cache = getattr(self, "_songdata_export_style_cache", None)
        if cache is not None:
            return cache

        thin_black = Side(style="thin", color="FF000000")
        cache = {
            "header_font": Font(name="맑은 고딕", size=11, bold=True, color="FFFFFFFF"),
            "header_fill": PatternFill(fill_type="solid", fgColor="FF000000"),
            "header_align": Alignment(horizontal="center"),
            "note_font": Font(name="Arial", size=10),
            "note_align": Alignment(horizontal="center"),
            "data_font": Font(name="맑은 고딕", size=11),
            "data_border": Border(left=thin_black, right=thin_black, top=thin_black, bottom=thin_black),
            "left_align": Alignment(horizontal="left"),
            "center_align": Alignment(horizontal="center"),
            "vlink_font": Font(name="Arial", size=10, color="FF0563C1", underline="single"),
            "blank_vlink_font": Font(name="Arial", size=10),
        }
        self._songdata_export_style_cache = cache
        return cache

    def _songdata_export_apply_layout(self, ws) -> None:
        ws.title = "음원 데이터"
        ws.freeze_panes = "A2"
        ws.sheet_view.zoomScale = 70
        ws.sheet_format.defaultRowHeight = 15.75
        ws.sheet_format.defaultColWidth = 12.6640625

        styles = self._songdata_export_styles()

        for block_idx, widths in enumerate(self._songdata_export_block_widths()):
            c = 1 + (block_idx * 5)

            for offset, width in enumerate(widths):
                ws.column_dimensions[get_column_letter(c + offset)].width = width

            ws.merge_cells(start_row=1, start_column=c, end_row=1, end_column=c + 3)

            header_cell = ws.cell(1, c)
            header_cell.font = styles["header_font"]
            header_cell.fill = styles["header_fill"]
            header_cell.alignment = styles["header_align"]

            note_cell = ws.cell(1, c + 4)
            note_cell.font = styles["note_font"]
            note_cell.alignment = styles["note_align"]
            note_cell.number_format = "@"

    def _songdata_export_set_idx_cell(self, cell, idx_text: str, *, first_block: bool) -> None:
        styles = self._songdata_export_styles()

        cell.font = styles["data_font"]
        cell.alignment = styles["center_align"]
        cell.border = styles["data_border"]

        s = (idx_text or "").strip()
        if not s:
            cell.value = None
            cell.number_format = "General" if first_block else "@"
            return

        if first_block and re.fullmatch(r"[+-]?\d+", s):
            try:
                cell.value = int(s)
                cell.number_format = "General"
                return
            except Exception:
                pass

        cell.value = s
        cell.number_format = "@"

    def _songdata_export_set_text_cell(self, cell, value: str, *, left: bool) -> None:
        styles = self._songdata_export_styles()

        cell.value = (value or "").strip() or None
        cell.font = styles["data_font"]
        cell.border = styles["data_border"]
        cell.number_format = "@"
        if left:
            cell.alignment = styles["left_align"]

    def _songdata_export_set_vlink_cell(self, cell, vlink: str) -> None:
        styles = self._songdata_export_styles()
        s = (vlink or "").strip()

        cell.number_format = "@"
        if s:
            cell.value = s
            cell.hyperlink = f"https://www.youtube.com/watch?v={s}"
            cell.font = styles["vlink_font"]
        else:
            cell.value = None
            cell.hyperlink = None
            cell.font = styles["blank_vlink_font"]

    def _export_songdata_xlsx_to_path(self, out_path: str) -> None:
        width_blocks = self._songdata_export_block_widths()

        q = QSqlQuery(self.db)
        q.prepare(
            "SELECT songdata_playlist_id, name, COALESCE(note, '') "
            "FROM songdata_playlists ORDER BY songdata_playlist_id ASC;"
        )
        if not q.exec():
            raise RuntimeError(q.lastError().text())

        playlists: list[dict] = []
        while q.next():
            playlists.append(
                {
                    "songdata_playlist_id": int(q.value(0)),
                    "name": str(q.value(1) or ""),
                    "note": str(q.value(2) or ""),
                    "items": [],
                }
            )

        if len(playlists) > len(width_blocks):
            raise RuntimeError(
                f"xlsx 블록 수({len(width_blocks)})보다 플레이리스트 수({len(playlists)})가 많습니다."
            )

        items_by_pid: dict[int, list[dict]] = {int(p["songdata_playlist_id"]): [] for p in playlists}
        qi = QSqlQuery(self.db)
        qi.prepare(
            "SELECT songdata_playlist_id, position, COALESCE(idx_text, ''), COALESCE(title, ''), "
            "       COALESCE(artist, ''), COALESCE(length_text, ''), COALESCE(vlink, '') "
            "FROM songdata_playlist_items "
            "ORDER BY songdata_playlist_id ASC, position ASC, item_id ASC;"
        )
        if not qi.exec():
            raise RuntimeError(qi.lastError().text())

        while qi.next():
            pid = int(qi.value(0))
            if pid not in items_by_pid:
                continue

            position = int(qi.value(1))
            if position > self._songdata_export_max_rows():
                playlist_name = next(
                    (str(p["name"] or "") for p in playlists if int(p["songdata_playlist_id"]) == pid),
                    str(pid),
                )
                raise RuntimeError(
                    f"플레이리스트 '{playlist_name}'의 position({position})이 최대 행 수({self._songdata_export_max_rows()})를 초과합니다."
                )

            items_by_pid[pid].append(
                {
                    "position": position,
                    "idx_text": str(qi.value(2) or ""),
                    "title": str(qi.value(3) or ""),
                    "artist": str(qi.value(4) or ""),
                    "length_text": str(qi.value(5) or ""),
                    "vlink": str(qi.value(6) or ""),
                }
            )

        wb = Workbook()
        ws = wb.active
        if ws is None:
            raise RuntimeError("워크북 시트 생성에 실패했습니다.")
        self._songdata_export_apply_layout(ws)

        for block_idx, _widths in enumerate(width_blocks):
            c = 1 + (block_idx * 5)

            if block_idx >= len(playlists):
                continue

            playlist = playlists[block_idx]
            ws.cell(1, c).value = playlist["name"] or None
            ws.cell(1, c + 4).value = playlist["note"] or None

            for item in items_by_pid.get(int(playlist["songdata_playlist_id"]), []):
                row = int(item["position"]) + 1

                self._songdata_export_set_idx_cell(
                    ws.cell(row, c),
                    item["idx_text"],
                    first_block=(block_idx == 0),
                )
                self._songdata_export_set_text_cell(ws.cell(row, c + 1), item["title"], left=True)
                self._songdata_export_set_text_cell(ws.cell(row, c + 2), item["artist"], left=False)
                self._songdata_export_set_text_cell(ws.cell(row, c + 3), item["length_text"], left=True)
                self._songdata_export_set_vlink_cell(ws.cell(row, c + 4), item["vlink"])

        wb.save(out_path)

    @staticmethod
    def _cell_to_text(v) -> str:
        if v is None:
            return ""
        # duration이 time/float로 들어오는 경우 대응
        if isinstance(v, time):
            total_min = v.hour * 60 + v.minute
            return f"{total_min}:{v.second:02d}"
        if isinstance(v, datetime):
            total_min = v.hour * 60 + v.minute
            return f"{total_min}:{v.second:02d}"
        if isinstance(v, timedelta):
            sec = int(v.total_seconds())
            return f"{sec // 60}:{sec % 60:02d}"
        if isinstance(v, float) and 0 < v < 1:
            sec = int(round(v * 86400))
            return f"{sec // 60}:{sec % 60:02d}"
        return str(v).strip()


    @staticmethod
    def _parse_length_text_to_sec(length_text: str) -> int | None:
        """길이 텍스트(원문)를 초(int)로 변환.

        허용 예:
        - 'M:SS', 'MM:SS'
        - 'H:MM:SS'

        파싱 불가/빈 값이면 None 반환 (원문은 length_text로 그대로 저장).
        """
        s = (length_text or "").strip()
        if not s:
            return None

        parts = [p.strip() for p in s.split(":")]
        if not all(parts):
            return None

        try:
            nums = [int(p) for p in parts]
        except ValueError:
            return None

        if len(nums) == 2:
            m, sec = nums
            if sec < 0 or sec >= 60 or m < 0:
                return None
            return m * 60 + sec

        if len(nums) == 3:
            h, m, sec = nums
            if h < 0 or m < 0 or m >= 60 or sec < 0 or sec >= 60:
                return None
            return h * 3600 + m * 60 + sec

        return None

    def _parse_songdata_xlsx(self, path: str) -> list[dict]:
        """시트의 '5열 블록(인덱스/제목/가수/시간/vlink)' 형태를 파싱.

        - 1행의 5번째 열은 기존 note처럼 유지한다.
        - 2행 이하의 5번째 열은 vlink로 저장한다.
        - 내부의 빈 행은 끊지 않고 그대로 보존한다.
        """
        wb = load_workbook(path, data_only=True)
        ws = wb.active
        if ws is None:
            raise ValueError("시트 형식이 잘못되었습니다. 확인 후 다시 시도하세요.")

        max_row = ws.max_row or 1
        max_col = ws.max_column or 1

        playlists: list[dict] = []

        c = 1
        while c <= max_col:
            header = self._cell_to_text(ws.cell(1, c).value)
            if not header:
                c += 1
                continue

            # 블록 유효성: 최소 5열(인덱스/제목/가수/시간/vlink)이 있어야 함
            if c + 4 > max_col:
                c += 1
                continue

            last_data_row = 0
            for r in range(2, max_row + 1):
                if any(self._cell_to_text(ws.cell(r, c + offset).value) for offset in range(5)):
                    last_data_row = r

            if last_data_row <= 0:
                c += 1
                continue

            note = self._cell_to_text(ws.cell(1, c + 4).value) if c + 4 <= max_col else ""
            items: list[dict] = []
            pos = 1

            for r in range(2, last_data_row + 1):
                idx_text = self._cell_to_text(ws.cell(r, c).value)
                title = self._cell_to_text(ws.cell(r, c + 1).value)
                artist = self._cell_to_text(ws.cell(r, c + 2).value)
                length_text = self._cell_to_text(ws.cell(r, c + 3).value)
                vlink = self._normalize_songdata_vlink(self._cell_to_text(ws.cell(r, c + 4).value))

                length_sec = self._parse_length_text_to_sec(length_text)

                items.append(
                    {
                        "position": pos,
                        "idx_text": idx_text,
                        "title": title,
                        "artist": artist,
                        "length_text": length_text,
                        "length_sec": length_sec,
                        "vlink": vlink,
                    }
                )
                pos += 1

            if items:
                playlists.append({"name": header, "note": (note if note else None), "items": items})
                # 관례적으로 (4열 블록 + 1열 공백/메모) → 5열 점프
                c += 5
            else:
                c += 1

        return playlists

    def _replace_songdata_in_db(self, playlists: list[dict]) -> None:
        total_items = sum(len(p["items"]) for p in playlists)
        total_steps = max(1, len(playlists) + total_items + 1)
        done = 0

        def step():
            nonlocal done
            done += 1
            pct = int(done * 100 / total_steps)
            self.songdataProgress.setValue(min(100, max(0, pct)))
            if done % 25 == 0:
                QApplication.processEvents()

        if not self.db.transaction():
            raise RuntimeError(f"DB transaction start failed: {self.db.lastError().text()}")

        try:
            q = QSqlQuery(self.db)

            # 기존 데이터 삭제(순서: child -> parent)
            if not q.exec("DELETE FROM songdata_playlist_items;"):
                raise RuntimeError(q.lastError().text())
            if not q.exec("DELETE FROM songdata_playlists;"):
                raise RuntimeError(q.lastError().text())
            step()

            for p in playlists:
                qp = QSqlQuery(self.db)
                qp.prepare("INSERT INTO songdata_playlists(name, note) VALUES (?, ?);")
                qp.addBindValue(p["name"])
                qp.addBindValue(p.get("note"))
                if not qp.exec():
                    raise RuntimeError(qp.lastError().text())

                pid = int(qp.lastInsertId())
                step()

                for item in p["items"]:
                    qi = QSqlQuery(self.db)
                    qi.prepare(
                        "INSERT INTO songdata_playlist_items(songdata_playlist_id, position, idx_text, title, artist, length_text, length_sec, vlink) "
                        "VALUES (?, ?, ?, ?, ?, ?, ?, ?);"
                    )
                    qi.addBindValue(pid)
                    qi.addBindValue(int(item["position"]))
                    qi.addBindValue(item.get("idx_text"))
                    qi.addBindValue(item["title"])
                    qi.addBindValue(item["artist"])
                    qi.addBindValue(item.get("length_text"))
                    qi.addBindValue(item.get("length_sec"))
                    qi.addBindValue(item.get("vlink"))
                    if not qi.exec():
                        raise RuntimeError(qi.lastError().text())
                    step()

            self._sync_songdata_tracks_to_master()

            if not self.db.commit():
                raise RuntimeError(f"DB commit failed: {self.db.lastError().text()}")

            self.songdataProgress.setValue(100)
            QApplication.processEvents()

        except Exception:
            self.db.rollback()
            raise



    # ---------------------------
    # AI 플레이리스트 탭 - setup/handlers
    # ---------------------------
    def _setup_aiplaylist_tab(self) -> None:
        # --- 좌측: AI 플리 편집(18곡 고정) ---
        self._ai_playlist_id: int | None = None
        self._ai_loading_guard = False

        # aiPlaylistNameEdit은 proto.py에 있다고 가정하되, 없으면 런타임에 동적 생성(레거시 호환)
        if not hasattr(self, "aiPlaylistNameEdit"):
            # 사용자 환경에서 proto.py에 없는 경우를 대비한 최소 fallback (원치 않으면 제거 가능)
            from PySide6.QtWidgets import QLineEdit
            self.aiPlaylistNameEdit = QLineEdit(self.AIPlaylistTab)
            self.aiPlaylistNameEdit.setObjectName("aiPlaylistNameEdit")
            # dropdown 아래에 삽입
            try:
                if hasattr(self, "verticalLayout_5"):
                    self.verticalLayout_5.insertWidget(1, self.aiPlaylistNameEdit)
            except Exception:
                pass

        self.aiPlaylistTableModel = QStandardItemModel(18, 4, self)
        self.aiPlaylistTableModel.setHorizontalHeaderLabels(["제목", "가수", "길이", "vlink"])
        self.AIPlaylistTable.setModel(self.aiPlaylistTableModel)
        self.AIPlaylistTable.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked | QAbstractItemView.EditTrigger.EditKeyPressed | QAbstractItemView.EditTrigger.AnyKeyPressed)

        # Ctrl+C / Ctrl+V
        self._ai_table_cp_filter = TSVCopyPasteFilter(self.AIPlaylistTable, self._paste_into_ai_playlist_table, self._copy_from_ai_playlist_table)
        self.AIPlaylistTable.installEventFilter(self._ai_table_cp_filter)

        self.aiPlaylistDropdown.currentIndexChanged.connect(self._on_ai_playlist_selected)
        self.addNewAIPlaylistButton.clicked.connect(self._on_add_new_ai_playlist)
        self.aiPlaylistSaveButton.clicked.connect(self._on_save_ai_playlist)

        # --- 우측: AI 플리 배치(매장/시간대/AI 플리) ---
        self.aiPutTableModel = QStandardItemModel(0, 3, self)
        self.aiPutTableModel.setHorizontalHeaderLabels(["매장", "시간대", "AI 플리"])
        self.AIPlaylistPutTable.setModel(self.aiPutTableModel)
        self.AIPlaylistPutTable.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked | QAbstractItemView.EditTrigger.EditKeyPressed | QAbstractItemView.EditTrigger.AnyKeyPressed)
        self.AIPlaylistPutTable.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.AIPlaylistPutTable.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)

        self._ai_put_delegate = AIPlaylistComboDelegate(self, self._fetch_ai_playlist_names, editable=True)
        self.AIPlaylistPutTable.setItemDelegateForColumn(2, self._ai_put_delegate)

        # 클릭 시 3열은 바로 콤보 편집 진입
        self.AIPlaylistPutTable.clicked.connect(self._on_ai_put_table_clicked)

        # Ctrl+C / Ctrl+V
        self._ai_put_cp_filter = TSVCopyPasteFilter(self.AIPlaylistPutTable, self._paste_into_ai_put_table, self._copy_from_ai_put_table)
        self.AIPlaylistPutTable.installEventFilter(self._ai_put_cp_filter)

        # 빈 영역 클릭/마지막 셀 Enter -> 행 추가
        self._ai_put_rowadd_filter = PutTableRowAddFilter(self.AIPlaylistPutTable, self._ai_put_add_row_interactive)
        self.AIPlaylistPutTable.installEventFilter(self._ai_put_rowadd_filter)
        self.AIPlaylistPutTable.viewport().installEventFilter(self._ai_put_rowadd_filter)

        # Delete/Backspace: 선택 셀 내용 비우기(스프레드시트처럼)
        self._ai_put_delete_filter = PutTableDeleteClearFilter(self.AIPlaylistPutTable, self._ai_put_clear_selection)
        self.AIPlaylistPutTable.installEventFilter(self._ai_put_delete_filter)
        
        # 변경 시 드래프트 저장
        self._suspend_ai_put_save = False
        self.aiPutTableModel.itemChanged.connect(self._on_ai_put_model_changed)

        self.PutAIPlaylistButton.clicked.connect(self._on_put_ai_playlists)

        # 최초 로드
        self.refresh_ai_playlist_dropdown(keep_current=False)
        self._load_ai_put_drafts()

    def refresh_ai_playlist_dropdown(self, keep_current: bool = True) -> None:
        cur = self.aiPlaylistDropdown.currentText().strip() if keep_current else ""
        self.aiPlaylistDropdown.blockSignals(True)
        try:
            self.aiPlaylistDropdown.clear()
            names = self._fetch_ai_playlist_names()
            self.aiPlaylistDropdown.addItems(names)
        finally:
            self.aiPlaylistDropdown.blockSignals(False)

        if cur:
            i = self.aiPlaylistDropdown.findText(cur)
            if i >= 0:
                self.aiPlaylistDropdown.setCurrentIndex(i)
                return
        if self.aiPlaylistDropdown.count() > 0:
            self.aiPlaylistDropdown.setCurrentIndex(0)
        else:
            self._set_ai_editor_empty()

    def _fetch_ai_playlist_names(self) -> list[str]:
        q = QSqlQuery(self.db)
        if not q.exec("SELECT name FROM ai_playlists ORDER BY name COLLATE NOCASE;"):
            raise RuntimeError(q.lastError().text())
        names=[]
        while q.next():
            names.append((q.value(0) or "").strip())
        return [n for n in names if n]

    def _set_ai_editor_empty(self):
        self._ai_playlist_id = None
        self._ai_loading_guard = True
        try:
            self.aiPlaylistNameEdit.setText("")
            for r in range(18):
                for c in range(4):
                    self.aiPlaylistTableModel.setItem(r, c, QStandardItem(""))
        finally:
            self._ai_loading_guard = False

    def _on_ai_playlist_selected(self, idx: int):
        if self._ai_loading_guard:
            return
        name = (self.aiPlaylistDropdown.currentText() or "").strip()
        if not name:
            self._set_ai_editor_empty()
            return
        try:
            self._load_ai_playlist(name)
        except Exception as e:
            QMessageBox.critical(self, "Load Error", str(e))
            self._set_ai_editor_empty()

    def _load_ai_playlist(self, name: str) -> None:
        self._ai_loading_guard = True
        try:
            q = QSqlQuery(self.db)
            q.prepare("SELECT ai_playlist_id, name FROM ai_playlists WHERE name = ?;")
            q.addBindValue(name)
            if not q.exec() or not q.next():
                raise RuntimeError("선택한 AI 플레이리스트를 DB에서 찾을 수 없습니다.")
            ai_id = int(q.value(0))
            self._ai_playlist_id = ai_id
            self.aiPlaylistNameEdit.setText(q.value(1) or "")

            qi = QSqlQuery(self.db)
            qi.prepare("""
                SELECT position, title, artist, length_text, COALESCE(vlink, '')
                FROM ai_playlist_items
                WHERE ai_playlist_id = ?
                ORDER BY position ASC;
            """)
            qi.addBindValue(ai_id)
            if not qi.exec():
                raise RuntimeError(qi.lastError().text())

            for r in range(18):
                for c in range(4):
                    self.aiPlaylistTableModel.setItem(r, c, QStandardItem(""))

            while qi.next():
                pos = int(qi.value(0))
                if pos < 1 or pos > 18:
                    continue
                r = pos - 1
                self.aiPlaylistTableModel.setItem(r, 0, QStandardItem(qi.value(1) or ""))
                self.aiPlaylistTableModel.setItem(r, 1, QStandardItem(qi.value(2) or ""))
                self.aiPlaylistTableModel.setItem(r, 2, QStandardItem(qi.value(3) or ""))
                self.aiPlaylistTableModel.setItem(r, 3, QStandardItem(qi.value(4) or ""))
        finally:
            self._ai_loading_guard = False

    def _on_add_new_ai_playlist(self):
        self.aiPlaylistDropdown.setCurrentIndex(-1)
        self._set_ai_editor_empty()
        self.aiPlaylistNameEdit.setFocus()

    def _copy_from_ai_playlist_table(self):
        self._copy_table_selection_to_clipboard(self.AIPlaylistTable, self.aiPlaylistTableModel)

    def _copy_from_ai_put_table(self):
        self._copy_table_selection_to_clipboard(self.AIPlaylistPutTable, self.aiPutTableModel)

    def _copy_table_selection_to_clipboard(self, table, model):
        sel = table.selectionModel()
        if sel is None or not sel.hasSelection():
            return
        indexes = sel.selectedIndexes()
        if not indexes:
            return

        min_r = min(i.row() for i in indexes)
        max_r = max(i.row() for i in indexes)
        min_c = min(i.column() for i in indexes)
        max_c = max(i.column() for i in indexes)

        selected = {(i.row(), i.column()) for i in indexes}

        lines=[]
        for r in range(min_r, max_r + 1):
            row=[]
            for c in range(min_c, max_c + 1):
                if (r, c) in selected:
                    item = model.item(r, c)
                    row.append((item.text() if item else "").strip())
                else:
                    row.append("")
            lines.append("\t".join(row))

        QApplication.clipboard().setText("\n".join(lines))

    def _paste_into_ai_playlist_table(self):
        """AIPlaylistTable에 TSV 붙여넣기 (제목/가수/길이/vlink 4열, 최대 18행)."""
        text = (QApplication.clipboard().text() or "").strip("\n\r")
        if not text.strip():
            return

        rows = [r for r in text.splitlines() if r is not None]
        data = [r.split("\t") for r in rows]

        # 헤더 자동 스킵
        if data and len(data[0]) >= 2:
            h0 = (data[0][0] or "").strip()
            h1 = (data[0][1] or "").strip()
            if h0 in ("제목", "title", "Title") and h1 in ("가수", "artist", "Artist"):
                data = data[1:]

        sel = self.AIPlaylistTable.selectionModel()
        if sel and sel.hasSelection():
            start = sel.selectedIndexes()[0]
            sr, sc = start.row(), start.column()
        else:
            sr, sc = 0, 0

        for r, row in enumerate(data):
            tr = sr + r
            if tr >= 18:
                break
            for c in range(min(4, len(row))):
                tc = sc + c
                if tc >= 4:
                    break
                self.aiPlaylistTableModel.setItem(tr, tc, QStandardItem((row[c] or "").strip()))

    def _on_save_ai_playlist(self):
        try:
            self._save_ai_playlist()
            QMessageBox.information(self, "완료", "AI 플레이리스트가 저장되었습니다.")
            cur = self.aiPlaylistNameEdit.text().strip()
            self.refresh_ai_playlist_dropdown(keep_current=False)
            i = self.aiPlaylistDropdown.findText(cur)
            if i >= 0:
                self.aiPlaylistDropdown.setCurrentIndex(i)
        except Exception as e:
            QMessageBox.critical(self, "Save Error", str(e))

    def _save_ai_playlist(self) -> None:
        name = (self.aiPlaylistNameEdit.text() or "").strip()
        if not name:
            raise RuntimeError("AI 플레이리스트 이름을 입력하세요.")

        items=[]
        for pos in range(1, 19):
            r = pos - 1
            title = (self.aiPlaylistTableModel.item(r, 0).text() if self.aiPlaylistTableModel.item(r, 0) else "").strip()
            artist = (self.aiPlaylistTableModel.item(r, 1).text() if self.aiPlaylistTableModel.item(r, 1) else "").strip()
            length_text = (self.aiPlaylistTableModel.item(r, 2).text() if self.aiPlaylistTableModel.item(r, 2) else "").strip()
            vlink = (self.aiPlaylistTableModel.item(r, 3).text() if self.aiPlaylistTableModel.item(r, 3) else "").strip()
            if not title or not artist:
                raise RuntimeError(f"{pos}번째 곡: 제목/가수는 필수입니다. (18곡 고정)")
            length_sec = self._parse_length_text_to_sec(length_text)
            items.append((pos, title, artist, length_text, length_sec, self._normalize_songdata_vlink(vlink)))

        if not self.db.transaction():
            raise RuntimeError(f"DB transaction start failed: {self.db.lastError().text()}")

        try:
            ai_id = self._ai_playlist_id
            if ai_id is None:
                q = QSqlQuery(self.db)
                q.prepare("INSERT INTO ai_playlists(name) VALUES (?);")
                q.addBindValue(name)
                if not q.exec():
                    raise RuntimeError(q.lastError().text())
                ai_id = int(q.lastInsertId())
                self._ai_playlist_id = ai_id
            else:
                q = QSqlQuery(self.db)
                q.prepare("UPDATE ai_playlists SET name = ? WHERE ai_playlist_id = ?;")
                q.addBindValue(name)
                q.addBindValue(int(ai_id))
                if not q.exec():
                    raise RuntimeError(q.lastError().text())

                qd = QSqlQuery(self.db)
                qd.prepare("DELETE FROM ai_playlist_items WHERE ai_playlist_id = ?;")
                qd.addBindValue(int(ai_id))
                if not qd.exec():
                    raise RuntimeError(qd.lastError().text())

            qi = QSqlQuery(self.db)
            qi.prepare("""
                INSERT INTO ai_playlist_items(ai_playlist_id, position, title, artist, length_text, length_sec, vlink)
                VALUES (?, ?, ?, ?, ?, ?, ?);
            """)
            for (pos, title, artist, length_text, length_sec, vlink) in items:
                qi.bindValue(0, int(ai_id))
                qi.bindValue(1, int(pos))
                qi.bindValue(2, title)
                qi.bindValue(3, artist)
                qi.bindValue(4, length_text)
                qi.bindValue(5, length_sec)
                qi.bindValue(6, vlink)
                if not qi.exec():
                    raise RuntimeError(qi.lastError().text())


            if not self.db.commit():
                raise RuntimeError(f"DB commit failed: {self.db.lastError().text()}")
        except Exception:
            self.db.rollback()
            raise

    # ---------------------------
    # AI 플리 배치(put table) - 드래프트 저장/불러오기
    # ---------------------------
    def _load_ai_put_drafts(self):
        if not hasattr(self, "aiPutTableModel"):
            return
        self._suspend_ai_put_save = True
        try:
            self.aiPutTableModel.removeRows(0, self.aiPutTableModel.rowCount())
            q = QSqlQuery(self.db)
            if not q.exec("SELECT row_order, store_name, time_label, ai_playlist_name FROM ai_playlist_put_drafts ORDER BY row_order;"):
                raise RuntimeError(q.lastError().text())
            while q.next():
                row = self.aiPutTableModel.rowCount()
                self.aiPutTableModel.insertRow(row)
                self.aiPutTableModel.setItem(row, 0, QStandardItem(q.value(1) or ""))
                self.aiPutTableModel.setItem(row, 1, QStandardItem(q.value(2) or ""))
                self.aiPutTableModel.setItem(row, 2, QStandardItem(q.value(3) or ""))
        finally:
            self._suspend_ai_put_save = False

    def _save_ai_put_drafts(self):
        if self._suspend_ai_put_save:
            return
        if not self.db.transaction():
            raise RuntimeError(f"DB transaction start failed: {self.db.lastError().text()}")
        try:
            qd = QSqlQuery(self.db)
            if not qd.exec("DELETE FROM ai_playlist_put_drafts;"):
                raise RuntimeError(qd.lastError().text())

            qi = QSqlQuery(self.db)
            sql = """
                INSERT INTO ai_playlist_put_drafts(row_order, store_name, time_label, ai_playlist_name)
                VALUES (?, ?, ?, ?);
            """
            if not qi.prepare(sql):
                raise RuntimeError(qi.lastError().text())

            for r in range(self.aiPutTableModel.rowCount()):
                store = (self.aiPutTableModel.item(r, 0).text() if self.aiPutTableModel.item(r, 0) else "").strip()
                tlabel = (self.aiPutTableModel.item(r, 1).text() if self.aiPutTableModel.item(r, 1) else "").strip()
                pl = (self.aiPutTableModel.item(r, 2).text() if self.aiPutTableModel.item(r, 2) else "").strip()
                if not store and not tlabel and not pl:
                    continue

                qi.bindValue(0, int(r + 1))
                qi.bindValue(1, store)
                qi.bindValue(2, tlabel)
                qi.bindValue(3, pl)

                if not qi.exec():
                    raise RuntimeError(qi.lastError().text())

                # 선택: result 정리 (clear() 아님)
                qi.finish()

            if not self.db.commit():
                raise RuntimeError(f"DB commit failed: {self.db.lastError().text()}")
        except Exception:
            self.db.rollback()
            raise


    def _on_ai_put_model_changed(self, item):
        if self._suspend_ai_put_save:
            return
        try:
            self._save_ai_put_drafts()
        except Exception as e:
            QMessageBox.critical(self, "Draft Save Error", str(e))

    def _paste_into_ai_put_table(self):
        """AIPlaylistPutTable에 TSV 붙여넣기 (매장/시간대/AI 플리 3열)."""
        text = (QApplication.clipboard().text() or "").strip("\n\r")
        if not text.strip():
            return
        rows = [r for r in text.splitlines() if r is not None]
        data = [r.split("\t") for r in rows]

        sel = self.AIPlaylistPutTable.selectionModel()
        if sel and sel.hasSelection():
            start = sel.selectedIndexes()[0]
            sr, sc = start.row(), start.column()
        else:
            sr, sc = 0, 0

        need_rows = sr + len(data)
        while self.aiPutTableModel.rowCount() < need_rows:
            self.aiPutTableModel.insertRow(self.aiPutTableModel.rowCount())

        self._suspend_ai_put_save = True
        try:
            for r, row in enumerate(data):
                tr = sr + r
                for c in range(min(3, len(row))):
                    tc = sc + c
                    if tc >= 3:
                        break
                    self.aiPutTableModel.setItem(tr, tc, QStandardItem((row[c] or "").strip()))
        finally:
            self._suspend_ai_put_save = False
            try:
                self._save_ai_put_drafts()
            except Exception as e:
                QMessageBox.critical(self, "Draft Save Error", str(e))



    def _ai_put_clear_selection(self) -> None:
        """AIPlaylistPutTable에서 선택된 셀의 내용을 비운다(Delete/Backspace)."""
        m = getattr(self, "aiPutTableModel", None)
        table = getattr(self, "AIPlaylistPutTable", None)
        if m is None or table is None:
            return

        sel = table.selectionModel()
        if sel is None or not sel.hasSelection():
            return

        indexes = [i for i in sel.selectedIndexes() if i.isValid()]
        if not indexes:
            return

        # 다량 편집 시 드래프트 저장을 1회로 축소
        self._suspend_ai_put_save = True
        try:
            for idx in indexes:
                r, c = idx.row(), idx.column()
                if r < 0 or r >= m.rowCount() or c < 0 or c >= m.columnCount():
                    continue
                m.setItem(r, c, QStandardItem(""))
        finally:
            self._suspend_ai_put_save = False

        try:
            self._save_ai_put_drafts()
        except Exception as e:
            QMessageBox.critical(self, "Draft Save Error", str(e))


    def _ai_put_row_is_blank(self, row: int) -> bool:
        m = self.aiPutTableModel
        if m is None or row < 0 or row >= m.rowCount():
            return True
        for c in range(m.columnCount()):
            idx = m.index(row, c)
            v = m.data(idx, Qt.ItemDataRole.EditRole)
            if v is None:
                v = m.data(idx, Qt.ItemDataRole.DisplayRole)
            if str(v or "").strip():
                return False
        return True

    def _ai_put_add_row_interactive(self, force_new: bool = False) -> None:
        """AIPlaylistPutTable 맨 아래에 행을 추가(또는 마지막 빈 행으로 이동)하고 편집을 시작."""
        m = self.aiPutTableModel
        if m is None:
            return

        # 클릭으로 추가할 때는 이미 비어있는 마지막 행을 재사용
        if (not force_new) and m.rowCount() > 0 and self._ai_put_row_is_blank(m.rowCount() - 1):
            r = m.rowCount() - 1
        else:
            r = m.rowCount()
            # 빈 행 생성 자체는 드래프트 저장에서 제외(사용자 입력이 생기면 그때 저장됨)
            self._suspend_ai_put_save = True
            try:
                m.insertRow(r)
                for c in range(m.columnCount()):
                    m.setItem(r, c, QStandardItem(""))
            finally:
                self._suspend_ai_put_save = False

        idx0 = m.index(r, 0)
        self.AIPlaylistPutTable.setCurrentIndex(idx0)
        self.AIPlaylistPutTable.scrollTo(idx0)
        self.AIPlaylistPutTable.edit(idx0)


    def _on_ai_put_table_clicked(self, index: QModelIndex):
        if not index.isValid():
            return
        if index.column() == 2:
            self.AIPlaylistPutTable.edit(index)

    def _on_put_ai_playlists(self):
        try:
            self._put_ai_playlists()
            QMessageBox.information(self, "완료", "AI 플레이리스트가 매장 시간대에 반영되었습니다.")
            self._save_ai_put_drafts()
        except Exception as e:
            QMessageBox.critical(self, "Put Error", str(e))

    def _put_ai_playlists(self) -> None:
        """AIPlaylistPutTable의 매장/시간대에 AI플리를 그대로 적용한다.

        - time_blocks.duration_min <= 60 인 경우만 허용
        - duration_min 기준 expected_song_count 만큼(<=18) 선두 곡을 삽입
        - current_playlist_items를 해당 블록에 대해 overwrite
        """
        rows=[]
        for r in range(self.aiPutTableModel.rowCount()):
            store = (self.aiPutTableModel.item(r, 0).text() if self.aiPutTableModel.item(r, 0) else "").strip()
            tlabel = (self.aiPutTableModel.item(r, 1).text() if self.aiPutTableModel.item(r, 1) else "").strip()
            plname = (self.aiPutTableModel.item(r, 2).text() if self.aiPutTableModel.item(r, 2) else "").strip()
            if not store and not tlabel and not plname:
                continue
            if not store or not tlabel or not plname:
                raise RuntimeError(f"{r+1}행: 매장/시간대/AI 플리 3개 값이 모두 필요합니다.")
            rows.append((r+1, store, tlabel, plname))

        if not rows:
            raise RuntimeError("삽입할 행이 없습니다.")

        invalid=[]
        resolved=[]
        for (rowno, store, tlabel, plname) in rows:
            qs=QSqlQuery(self.db)
            qs.prepare("SELECT store_id FROM stores WHERE name = ?;")
            qs.addBindValue(store)
            if not qs.exec() or not qs.next():
                raise RuntimeError(f"{rowno}행: 매장 '{store}' 을(를) DB에서 찾을 수 없습니다.")
            store_id=int(qs.value(0))

            qb=QSqlQuery(self.db)
            qb.prepare("SELECT block_id, duration_min, expected_song_count FROM time_blocks WHERE store_id = ? AND label = ?;")
            qb.addBindValue(store_id)
            qb.addBindValue(tlabel)
            if not qb.exec() or not qb.next():
                raise RuntimeError(f"{rowno}행: 시간대 '{tlabel}' 을(를) DB에서 찾을 수 없습니다. (매장: {store})")
            block_id=int(qb.value(0))
            duration=int(qb.value(1))
            expected=int(qb.value(2))

            if duration > 60:
                invalid.append(f"{rowno}행: {store} / {tlabel} (duration={duration}분)")
                continue

            qa=QSqlQuery(self.db)
            qa.prepare("SELECT ai_playlist_id FROM ai_playlists WHERE name = ?;")
            qa.addBindValue(plname)
            if not qa.exec() or not qa.next():
                raise RuntimeError(f"{rowno}행: AI 플레이리스트 '{plname}' 을(를) DB에서 찾을 수 없습니다.")
            ai_id=int(qa.value(0))
            resolved.append((rowno, store_id, block_id, expected, ai_id))

        if invalid:
            raise RuntimeError("1시간 초과 시간대가 포함되어 있습니다.\n" + "\n".join(invalid))

        if not self.db.transaction():
            raise RuntimeError(f"DB transaction start failed: {self.db.lastError().text()}")

        touched=set()
        try:
            for (rowno, store_id, block_id, expected, ai_id) in resolved:
                qi=QSqlQuery(self.db)
                qi.prepare("""
                    SELECT position, title, artist, length_text, length_sec, COALESCE(vlink, '')
                    FROM ai_playlist_items
                    WHERE ai_playlist_id = ?
                    ORDER BY position ASC;
                """)
                qi.addBindValue(ai_id)
                if not qi.exec():
                    raise RuntimeError(qi.lastError().text())

                ai_items=[]
                while qi.next():
                    pos=int(qi.value(0))
                    if pos<1 or pos>18:
                        continue
                    ai_items.append((pos, qi.value(1) or "", qi.value(2) or "", qi.value(3) or "", qi.value(4), qi.value(5) or ""))
                if len(ai_items) < expected:
                    raise RuntimeError(f"{rowno}행: AI 플리 아이템 수가 부족합니다. (필요 {expected}곡, 보유 {len(ai_items)}곡)")

                qd=QSqlQuery(self.db)
                qd.prepare("DELETE FROM current_playlist_items WHERE block_id = ?;")
                qd.addBindValue(int(block_id))
                if not qd.exec():
                    raise RuntimeError(qd.lastError().text())

                for i in range(expected):
                    _, title, artist, length_text, length_sec, vlink = ai_items[i]
                    title=str(title).strip()
                    artist=str(artist).strip()
                    length_text=str(length_text or "").strip()
                    vlink = self._normalize_songdata_vlink(vlink)
                    if not title or not artist:
                        raise RuntimeError(f"{rowno}행: AI 플리 곡 데이터가 비어 있습니다. (title/artist)")

                    track_id = self._get_or_create_track_id(
                        title=title,
                        artist=artist,
                        length_text=length_text,
                        length_sec=(int(length_sec) if length_sec is not None else None),
                        vlink=vlink,
                        sync_vlink=bool(vlink),
                    )

                    qc=QSqlQuery(self.db)
                    qc.prepare("INSERT OR REPLACE INTO current_playlist_items(block_id, position, track_id) VALUES (?, ?, ?);")
                    qc.addBindValue(int(block_id))
                    qc.addBindValue(int(i+1))
                    qc.addBindValue(int(track_id))
                    if not qc.exec():
                        raise RuntimeError(qc.lastError().text())

                touched.add(store_id)

            for store_id in touched:
                self._touch_store_last_playlist_generated_at(int(store_id))

            if not self.db.commit():
                raise RuntimeError(f"DB commit failed: {self.db.lastError().text()}")
        except Exception:
            self.db.rollback()
            raise


    # ---------------------------
    # 홍보곡 탭 - 홍보곡 관리 탭 (표시/편집/저장 + 드롭다운 리로드)
    # ---------------------------
    def _setup_promoted_song_tab(self) -> None:
        """홍보곡 탭 UI 시그널/모델 초기화."""
        self._promoted_loading_guard = False
        self._suspend_promoted_table_signals = False

        self.ManagePromotedSongDropdown.currentIndexChanged.connect(self._on_manage_promoted_dropdown_changed)
        self.manageImportXlsxButton.clicked.connect(self.import_promoted_xlsx)
        self.manageExportXlsxButton.clicked.connect(self.export_promoted_xlsx)
        self.manageSaveSongdataButton.clicked.connect(self.save_manage_promoted_changes)
        self.managePromotedAddSongButton.clicked.connect(self._on_manage_promoted_add_song)
        self.managePromotedDeleteSongButton.clicked.connect(self._on_manage_promoted_delete_song)
        # PromotedSongTab 내부 탭 전환(Manage 탭 진입 감지)
        self.tabWidget.currentChanged.connect(self._on_promoted_subtab_changed)

        # 메타 테이블 모델
        self._manage_promoted_meta_model = QStandardItemModel(0, 6, self)
        self._manage_promoted_meta_model.setHorizontalHeaderLabels(["제목", "가수", "길이", "vlink", "홍보기간", "특이사항"])
        self.managePromotedMetaTable.setModel(self._manage_promoted_meta_model)

        # 고객(매장/시간대) 테이블 모델
        self._manage_promoted_customer_model = QStandardItemModel(0, 3, self)
        self._manage_promoted_customer_model.setHorizontalHeaderLabels(["매장", "시간", "순서"])
        self.managePromotedCustomerTable.setModel(self._manage_promoted_customer_model)

        # 테이블 편집(엑셀처럼)
        for tv in (self.managePromotedMetaTable, self.managePromotedCustomerTable):
            tv.setEditTriggers(
                tv.EditTrigger.DoubleClicked
                | tv.EditTrigger.SelectedClicked
                | tv.EditTrigger.EditKeyPressed
            )
            tv.setSelectionBehavior(tv.SelectionBehavior.SelectItems)
            tv.setSelectionMode(tv.SelectionMode.ExtendedSelection)

        # customer table: Ctrl+C / Ctrl+V, Delete/Backspace clear, 빈영역 클릭/Enter로 행 추가
        self._promoted_customer_cp_filter = TSVCopyPasteFilter(
            self.managePromotedCustomerTable,
            self._paste_into_manage_promoted_customer_table,
            lambda: self._copy_table_selection_to_clipboard(
                self.managePromotedCustomerTable, self._manage_promoted_customer_model
            ),
        )
        self.managePromotedCustomerTable.installEventFilter(self._promoted_customer_cp_filter)

        self._promoted_customer_rowadd_filter = PutTableRowAddFilter(
            self.managePromotedCustomerTable,
            self._manage_promoted_customer_add_row_interactive,
        )
        self.managePromotedCustomerTable.installEventFilter(self._promoted_customer_rowadd_filter)
        self.managePromotedCustomerTable.viewport().installEventFilter(self._promoted_customer_rowadd_filter)

        self._promoted_customer_delete_filter = PutTableDeleteClearFilter(
            self.managePromotedCustomerTable,
            self._manage_promoted_customer_clear_selection,
        )
        self.managePromotedCustomerTable.installEventFilter(self._promoted_customer_delete_filter)

        # 마지막에 항상 1줄 빈 행 유지
        self._manage_promoted_customer_model.itemChanged.connect(self._on_manage_promoted_customer_model_changed)

        # 초기 상태(데이터가 없어도 드롭다운 선택 가능하게)
        self._reload_manage_promoted_dropdown(keep_current=False)
        # AddPromotedSongTab: insertPromotedList에 campaigns 목록 표시(체크박스)
        if hasattr(self, "insertPromotedList") and hasattr(self, "insertPromotedIntoListButton"):
            self._setup_insert_promoted_list()
            self._setup_insert_promoted_bulk_buttons()
            self._setup_insert_promoted_into_list_button()
            self._reload_insert_promoted_list()
        
        # FindSongTab: 곡 사용 매장 찾기 - 요청 리스트(제목/가수) 입력 테이블 세팅
        if hasattr(self, "findWhereSongUsedReqList"):
            self._setup_find_where_song_used_req_table()

        # FindSongTab: 결과 리스트(출력 시트) 테이블 세팅
        if hasattr(self, "findWhereSongUsedResultList"):
            self._setup_find_where_song_used_result_table()
        # FindSongTab: 조회 버튼
        if hasattr(self, "findWhereSongUsedButton"):
            self.findWhereSongUsedButton.clicked.connect(self._run_find_where_song_used_query)
            
        # PromotedSongResultTab: 홍보곡 결과 - 요청 메타(제목/가수/홍보 기간) 입력 테이블 세팅
        if hasattr(self, "promotedSongResultReqMetaList"):
            self._setup_promoted_song_result_req_meta_table()

        # PromotedSongResultTab: 홍보곡 결과 - 요청 리스트(매장명/홍보 기간/시간대/횟수) 입력 테이블 세팅
        if hasattr(self, "promotedSongResultReqList"):
            self._setup_promoted_song_result_req_table()

        # PromotedSongResultTab: 결과 리스트(출력 테이블) 초기화
        if hasattr(self, "promotedSongResultList"):
            self._setup_promoted_song_result_output_list()

        # PromotedSongResultTab: 결과 생성/전체 복사 버튼
        if hasattr(self, "promotedSongResultButton"):
            self.promotedSongResultButton.clicked.connect(self._run_promoted_song_result_query)
        
        if hasattr(self, "copyPromotedSongResultButton"):
            self.copyPromotedSongResultButton.clicked.connect(self._copy_promoted_song_result_all)
            

    def _on_enter_promoted_song_tab(self) -> None:
        """메인 탭에서 PromotedSongTab으로 들어왔을 때."""
        try:
            if self.tabWidget.currentWidget() is self.ManagePromotedSongTab:
                self._reload_manage_promoted_dropdown(keep_current=True)
        except Exception:
            return

    def _on_promoted_subtab_changed(self, idx: int) -> None:
        """PromotedSongTab 내부 탭 전환 시, 각 탭 진입에 필요한 UI 갱신 수행."""
        w = self.tabWidget.widget(idx)
        if w is self.ManagePromotedSongTab:
            self._reload_manage_promoted_dropdown(keep_current=True)
        elif w is self.AddPromotedSongTab:
            self._reload_insert_promoted_list()

    def _is_campaign_expired(self, promo_period_text: str, promo_end_date: object | None = None) -> bool:
        """홍보곡 만료 여부를 반환한다.

        - promo_end_date가 있으면 이를 우선 사용
        - 없으면 promo_period_text를 parse_promo_period_text()로 파싱하여 end date를 사용
        - purge_expired_campaigns()와 동일하게 'end_date < today'면 만료로 간주
        """
        end_iso = (str(promo_end_date).strip() if promo_end_date is not None else "")
        if not end_iso:
            _, end_iso2 = parse_promo_period_text(promo_period_text)
            end_iso = (end_iso2 or "").strip()
        if not end_iso:
            return False
        today_str = date.today().strftime("%Y-%m-%d")
        return end_iso < today_str

    def _reload_manage_promoted_dropdown(self, keep_current: bool = True) -> None:
        """campaigns를 드롭다운에 채움.

        - keep_current=True면 기존 선택(campaign_id)을 유지 시도
        - 데이터가 없으면 '(홍보곡 없음)' placeholder 1개 유지
        - 기존 선택이 사라졌으면: 첫 항목 또는 placeholder로 초기 상태처럼 처리
        """

        # 요청에 따라 기간이 지난 홍보곡을 삭제하지 않음.        
        # try:
        #     purge_expired_campaigns(self.db)
        # except Exception:
        #     pass
        
        cb = self.ManagePromotedSongDropdown
        prev_id = cb.currentData() if keep_current else None

        cb.blockSignals(True)
        try:
            cb.clear()

            q = QSqlQuery(self.db)
            ok = q.exec(
                """
                SELECT campaign_id, title, artist, length_text, COALESCE(vlink, ''), promo_period_text, promo_end_date
                FROM campaigns
                ORDER BY title, artist, promo_period_text, campaign_id
                """
            )
            if not ok:
                cb.addItem("(홍보곡 없음)", None)
                cb.setCurrentIndex(0)
                self._render_manage_promoted_song(None)
                return

            rows: list[tuple[int, str, str, str, str, str, object, bool]] = []
            while q.next():
                cid = int(q.value(0))
                title = (q.value(1) or "").strip()
                artist = (q.value(2) or "").strip()
                leng = (q.value(3) or "").strip()
                vlink = (q.value(4) or "").strip()
                promo = (q.value(5) or "").strip()
                promo_end = q.value(6)
                expired = self._is_campaign_expired(promo, promo_end)
                rows.append((cid, title, artist, leng, vlink, promo, promo_end, expired))

            # 정렬 기준: (진행중 우선) + 기존 기준(title/artist/promo_period_text)을 유지
            # - SQL의 ORDER BY(title/artist/promo_period_text/campaign_id) 결과를 먼저 받고
            # - Python stable sort로 만료(홍보 종료)만 뒤로 보낸다.
            rows.sort(key=lambda x: (1 if x[7] else 0))

            ids: list[int] = []
            for n, (cid, title, artist, leng, vlink, promo, _promo_end, expired) in enumerate(rows, start=1):
                suffix = " [홍보 종료]" if expired else ""
                null_vlink = "[vlink = NULL]" if not vlink else ""
                cb.addItem(f"{n}. {title} / {artist} / {leng} / {vlink}{null_vlink} / {promo}{suffix}", cid)
                ids.append(cid)

            if not ids:
                cb.addItem("(홍보곡 없음)", None)
                cb.setCurrentIndex(0)
                self._render_manage_promoted_song(None)
                return

            if prev_id is not None and int(prev_id) in ids:
                cb.setCurrentIndex(ids.index(int(prev_id)))
            else:
                cb.setCurrentIndex(0)

            self._render_manage_promoted_song(cb.currentData())
        finally:
            cb.blockSignals(False)

    def _on_manage_promoted_add_song(self) -> None:
        """홍보곡 캠페인(메타)을 수동으로 추가하고 드롭다운을 리로드한다."""
        dlg = QDialog(self)
        dlg.setWindowTitle("홍보곡 추가")

        layout = QVBoxLayout(dlg)
        layout.addWidget(QLabel("추가할 홍보곡 메타데이터를 입력하세요."))

        title_edit = QLineEdit(dlg)
        title_edit.setPlaceholderText("제목 (필수)")
        layout.addWidget(QLabel("제목"))
        layout.addWidget(title_edit)

        artist_edit = QLineEdit(dlg)
        artist_edit.setPlaceholderText("가수 (필수)")
        layout.addWidget(QLabel("가수"))
        layout.addWidget(artist_edit)

        length_edit = QLineEdit(dlg)
        length_edit.setPlaceholderText("길이 예: 3:21 (필수)")
        layout.addWidget(QLabel("길이"))
        layout.addWidget(length_edit)
        vlink_edit = QLineEdit(dlg)
        vlink_edit.setPlaceholderText("vlink (필수)")
        layout.addWidget(QLabel("vlink"))
        layout.addWidget(vlink_edit)


        promo_edit = QLineEdit(dlg)
        promo_edit.setPlaceholderText("홍보기간 예: 25/12/16 ~ 26/01/12 (4주) (필수)")
        layout.addWidget(QLabel("홍보기간"))
        layout.addWidget(promo_edit)

        note_edit = QPlainTextEdit(dlg)
        try:
            note_edit.setPlaceholderText("특이사항 (선택)")
        except Exception:
            pass
        note_edit.setFixedHeight(80)
        layout.addWidget(QLabel("특이사항"))
        layout.addWidget(note_edit)

        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            parent=dlg,
        )
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        layout.addWidget(btns)

        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        title = (title_edit.text() or "").strip()
        artist = (artist_edit.text() or "").strip()
        length_text = (length_edit.text() or "").strip()
        vlink = self._normalize_songdata_vlink((vlink_edit.text() or "").strip())
        promo_period_text = (promo_edit.text() or "").strip()
        note = (note_edit.toPlainText() or "").strip()

        if not title or not artist or not length_text or not vlink or not promo_period_text:
            QMessageBox.warning(self, "입력 필요", "제목/가수/길이/홍보기간/vlink은 필수입니다.")
            return

        # 길이 간단 정규화: M:S -> M:SS
        m = re.match(r"^\s*(\d{1,3})\s*:\s*(\d{1,2})\s*$", length_text)
        if m:
            length_text = f"{int(m.group(1))}:{int(m.group(2)):02d}"

        promo_period_text = self._normalize_promoted_promo_period_text(promo_period_text)
        promo_start_date, promo_end_date = parse_promo_period_text(promo_period_text)

        q = QSqlQuery(self.db)
        q.prepare(
            """
            INSERT INTO campaigns (
                track_id,
                title,
                artist,
                length_text,
                vlink,
                promo_period_text,
                promo_start_date,
                promo_end_date,
                note
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """
        )
        q.addBindValue(None)  # track_id
        q.addBindValue(title)
        q.addBindValue(artist)
        q.addBindValue(length_text if length_text else None)
        q.addBindValue(vlink)
        q.addBindValue(promo_period_text)
        q.addBindValue(promo_start_date)
        q.addBindValue(promo_end_date)
        q.addBindValue(note if note else None)

        if not self.db.transaction():
            QMessageBox.critical(self, "DB Error", f"트랜잭션 시작 실패: {self.db.lastError().text()}")
            return

        if not q.exec():
            self.db.rollback()
            QMessageBox.warning(self, "DB Error", f"홍보곡 추가 실패: {q.lastError().text()}")
            return

        if not self.db.commit():
            self.db.rollback()
            QMessageBox.warning(self, "DB Error", f"커밋 실패: {self.db.lastError().text()}")
            return

        self._reload_manage_promoted_dropdown(keep_current=True)
        QMessageBox.information(self, "완료", "홍보곡 삽입이 완료되었습니다.")

    def _on_manage_promoted_delete_song(self) -> None:
        """현재 드롭다운에서 선택된 홍보곡 캠페인을 DB에서 삭제하고 드롭다운을 리로드한다."""
        cb = self.ManagePromotedSongDropdown
        campaign_id = cb.currentData()

        if campaign_id is None:
            QMessageBox.information(self, "홍보곡 삭제", "선택된 홍보곡이 없습니다.")
            return

        try:
            cid = int(campaign_id)
        except Exception:
            QMessageBox.warning(self, "홍보곡 삭제", "선택된 홍보곡 ID가 올바르지 않습니다.")
            return

        if not self.db.isOpen():
            QMessageBox.critical(self, "홍보곡 삭제 실패", "DB가 열려있지 않습니다.")
            return

        if not self.db.transaction():
            QMessageBox.critical(self, "DB Error", f"트랜잭션 시작 실패: {self.db.lastError().text()}")
            return

        # FK 제약 조건 안전을 위해 슬롯을 먼저 삭제
        qd = QSqlQuery(self.db)
        qd.prepare("DELETE FROM campaign_slots WHERE campaign_id = ?;")
        qd.addBindValue(cid)
        if not qd.exec():
            self.db.rollback()
            QMessageBox.warning(self, "DB Error", f"홍보곡 삭제 실패: {qd.lastError().text()}")
            return

        q = QSqlQuery(self.db)
        q.prepare("DELETE FROM campaigns WHERE campaign_id = ?;")
        q.addBindValue(cid)
        if not q.exec():
            self.db.rollback()
            QMessageBox.warning(self, "DB Error", f"홍보곡 삭제 실패: {q.lastError().text()}")
            return

        if not self.db.commit():
            self.db.rollback()
            QMessageBox.warning(self, "DB Error", f"커밋 실패: {self.db.lastError().text()}")
            return

        self._reload_manage_promoted_dropdown(keep_current=False)
        QMessageBox.information(self, "완료", "홍보곡 삭제가 완료되었습니다.")
 

    def _on_manage_promoted_dropdown_changed(self, idx: int) -> None:
        if self._promoted_loading_guard:
            return
        cb = self.ManagePromotedSongDropdown
        cid = cb.itemData(idx) if idx >= 0 else None
        self._render_manage_promoted_song(cid)

    def _render_manage_promoted_song(self, campaign_id: int | None) -> None:
        """드롭다운 선택에 따라 meta/customer 테이블에 출력."""
        self._promoted_loading_guard = True
        self._suspend_promoted_table_signals = True
        try:
            self._manage_promoted_meta_model.clear()
            self._manage_promoted_meta_model.setColumnCount(6)
            self._manage_promoted_meta_model.setHorizontalHeaderLabels(["제목", "가수", "길이", "vlink", "홍보기간", "특이사항"])

            self._manage_promoted_customer_model.clear()
            self._manage_promoted_customer_model.setColumnCount(3)
            self._manage_promoted_customer_model.setHorizontalHeaderLabels(["매장", "시간", "순서"])

            if not campaign_id:
                self._ensure_manage_promoted_customer_trailing_blank()
                return

            q = QSqlQuery(self.db)
            q.prepare(
                """
                SELECT title, artist, length_text, COALESCE(vlink, ''), promo_period_text, note
                FROM campaigns
                WHERE campaign_id = ?
                """
            )
            q.bindValue(0, int(campaign_id))
            if q.exec() and q.next():
                self._manage_promoted_meta_model.appendRow(
                    [
                        QStandardItem((q.value(0) or "").strip()),
                        QStandardItem((q.value(1) or "").strip()),
                        QStandardItem((q.value(2) or "").strip()),
                        QStandardItem((q.value(3) or "").strip()),
                        QStandardItem((q.value(4) or "").strip()),
                        QStandardItem((q.value(5) or "").strip()),
                    ]
                )

            qs = QSqlQuery(self.db)
            qs.prepare(
                """
                SELECT s.name, cs.time_label, cs.play_order
                FROM campaign_slots cs
                JOIN stores s ON s.store_id = cs.store_id
                WHERE cs.campaign_id = ?
                ORDER BY s.name, cs.time_label, cs.play_order
                """
            )
            qs.bindValue(0, int(campaign_id))
            if qs.exec():
                while qs.next():
                    self._manage_promoted_customer_model.appendRow(
                        [
                            QStandardItem((qs.value(0) or "").strip()),
                            QStandardItem((qs.value(1) or "").strip()),
                            QStandardItem(str(qs.value(2))),
                        ]
                    )

            self._ensure_manage_promoted_customer_trailing_blank()
            self.managePromotedMetaTable.resizeColumnsToContents()
            self.managePromotedCustomerTable.resizeColumnsToContents()
        finally:
            self._suspend_promoted_table_signals = False
            self._promoted_loading_guard = False

    # ---- customer table: Excel-like helpers ----
    def _manage_promoted_customer_add_row_interactive(self, force_new: bool = False) -> None:
        m = self._manage_promoted_customer_model
        if m.rowCount() == 0:
            m.insertRow(0)
            return
        last = m.rowCount() - 1
        if force_new or not self._is_manage_promoted_customer_row_empty(last):
            m.insertRow(m.rowCount())
        self.managePromotedCustomerTable.setCurrentIndex(m.index(m.rowCount() - 1, 0))
        self.managePromotedCustomerTable.edit(m.index(m.rowCount() - 1, 0))

    def _manage_promoted_customer_clear_selection(self) -> None:
        m = self._manage_promoted_customer_model
        table = self.managePromotedCustomerTable
        sel = table.selectionModel()
        if sel is None or not sel.hasSelection():
            return
        indexes = [i for i in sel.selectedIndexes() if i.isValid()]
        if not indexes:
            return

        self._suspend_promoted_table_signals = True
        try:
            for idx in indexes:
                m.setItem(idx.row(), idx.column(), QStandardItem(""))
        finally:
            self._suspend_promoted_table_signals = False

        self._ensure_manage_promoted_customer_trailing_blank()

    def _on_manage_promoted_customer_model_changed(self, _item: QStandardItem) -> None:
        if self._suspend_promoted_table_signals:
            return
        self._ensure_manage_promoted_customer_trailing_blank()

    def _ensure_manage_promoted_customer_trailing_blank(self) -> None:
        m = self._manage_promoted_customer_model
        if m.rowCount() == 0:
            m.insertRow(0)
            return
        if not self._is_manage_promoted_customer_row_empty(m.rowCount() - 1):
            m.insertRow(m.rowCount())

    def _is_manage_promoted_customer_row_empty(self, row: int) -> bool:
        m = self._manage_promoted_customer_model

        def cell_text(c: int) -> str:
            it = m.item(row, c)
            return (it.text() if it else "").strip()

        return cell_text(0) == "" and cell_text(1) == "" and cell_text(2) == ""

    def _paste_into_manage_promoted_customer_table(self) -> None:
        text = (QApplication.clipboard().text() or "").strip("\n\r")
        if not text.strip():
            return

        data = [r.split("\t") for r in text.splitlines()]

        sel = self.managePromotedCustomerTable.selectionModel()
        if sel and sel.hasSelection():
            start = sel.selectedIndexes()[0]
            sr, sc = start.row(), start.column()
        else:
            sr, sc = 0, 0

        need_rows = sr + len(data)
        while self._manage_promoted_customer_model.rowCount() < need_rows:
            self._manage_promoted_customer_model.insertRow(self._manage_promoted_customer_model.rowCount())

        self._suspend_promoted_table_signals = True
        try:
            for r, row in enumerate(data):
                tr = sr + r
                for c in range(min(3, len(row))):
                    tc = sc + c
                    if tc >= 3:
                        break
                    self._manage_promoted_customer_model.setItem(tr, tc, QStandardItem((row[c] or "").strip()))
        finally:
            self._suspend_promoted_table_signals = False

        self._ensure_manage_promoted_customer_trailing_blank()

    # ---------------------------
    # 홍보곡 탭 (범용) - 홍보 기간 텍스트 정규화
    # ---------------------------
    def _normalize_promoted_promo_period_text(self, promo: str) -> str:
        """홍보 기간 텍스트를 YY/MM/DD ~ YY/MM/DD (N주) 형태로 정규화."""
        s = (promo or "").strip()
        if not s:
            return s

        m = re.match(
            r"^\s*(?:(\d{2,4})\s*/\s*)?(\d{1,2})\s*/\s*(\d{1,2})\s*~\s*(?:(\d{2,4})\s*/\s*)?(\d{1,2})\s*/\s*(\d{1,2})\s*\(\s*(\d+)\s*주\s*\)\s*$",
            s,
        )
        if not m:
            return s

        y1_s, mo1_s, d1_s, y2_s, mo2_s, d2_s, w_s = m.groups()
        mo1, d1 = int(mo1_s), int(d1_s)
        mo2, d2 = int(mo2_s), int(d2_s)
        weeks = int(w_s)

        def to_yy(y: int) -> int:
            return y % 100

        now_year = date.today().year

        if y1_s:
            y1 = int(y1_s)
            if y1 >= 100:
                y1 = to_yy(y1)
        else:
            y1 = to_yy(now_year)

        if y2_s:
            y2 = int(y2_s)
            if y2 >= 100:
                y2 = to_yy(y2)
        else:
            y2 = y1 + (1 if (mo2, d2) < (mo1, d1) else 0)
            y2 = y2 % 100

        return f"{y1:02d}/{mo1:02d}/{d1:02d} ~ {y2:02d}/{mo2:02d}/{d2:02d} ({weeks}주)"


    # ---------------------------
    # 홍보곡 탭 - 홍보곡 관리 탭 (Export - DB -> xlsx, C2 블록)
    # ---------------------------
    def export_promoted_xlsx(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self,
            "홍보곡 xlsx 저장",
            "",
            "Excel Files (*.xlsx);;All Files (*)",
        )
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"

        try:
            
            # 현재 화면의 편집값(vlink 포함)을 먼저 DB에 반영한 뒤 export해야
            # F열(vlink)이 최신값으로 나간다.
            self.save_manage_promoted_changes()
            wb = Workbook()
            ws = wb.active
            if ws is None:
                raise RuntimeError("워크북 시트 생성에 실패했습니다.")
            ws.title = "Sheet1"

            # Export 대상: campaigns 테이블 전체(드롭다운/현재 선택과 무관)
            q = QSqlQuery(self.db)
            if not q.exec(
                """
                SELECT campaign_id, title, artist, IFNULL(length_text,''), IFNULL(vlink,''), promo_period_text, IFNULL(note,'')
                FROM campaigns
                ORDER BY campaign_id DESC
                """
            ):
                raise RuntimeError(q.lastError().text())
            
            # 슬롯 조회(재사용)
            qs = QSqlQuery(self.db)
            if not qs.prepare(
                """
                SELECT s.name, cs.time_label, cs.play_order
                FROM campaign_slots cs
                JOIN stores s ON s.store_id = cs.store_id
                WHERE cs.campaign_id = ?
                ORDER BY s.name, cs.time_label, cs.play_order
                """
            ):
                raise RuntimeError(qs.lastError().text())
            r = 2
            count = 0

            while q.next():
                campaign_id = int(q.value(0))
                title = (q.value(1) or "").strip()
                artist = (q.value(2) or "").strip()
                length_text = (q.value(3) or "").strip()
                vlink = (q.value(4) or "").strip()
                promo = (q.value(5) or "").strip()
                note = (q.value(6) or "").strip()

                # C2부터 블록(Import 템플릿과 동일)
                ws.cell(r, 3, value=title)
                ws.cell(r, 4, value=artist)
                ws.cell(r, 5, value=length_text)
                ws.cell(r, 6, value=vlink)
                ws.cell(r, 7, value=promo)
                ws.cell(r + 1, 7, value=note)
                
                # slots 헤더(사람이 보기 좋게 유지; Import 시에는 자동 스킵될 수 있음)
                ws.cell(r + 1, 3, value="매장")
                ws.cell(r + 1, 4, value="시간")
                ws.cell(r + 1, 5, value="순서")

                rr = r + 2


                qs.bindValue(0, campaign_id)
                if not qs.exec():
                    raise RuntimeError(qs.lastError().text())

                while qs.next():
                    ws.cell(rr, 3, value=(qs.value(0) or "").strip())
                    ws.cell(rr, 4, value=(qs.value(1) or "").strip())
                    try:
                        ws.cell(rr, 5, value=int(qs.value(2)))
                    except Exception:
                        ws.cell(rr, 5, value=str(qs.value(2)))
                    rr += 1

                # rr 행은 비워둔 채(빈 줄) 다음 블록으로 이동
                r = rr + 1
                count += 1
            if count == 0:
                QMessageBox.information(self, "Export", "Export할 홍보곡이 없습니다.")
                return

            wb.save(path)
            
            QMessageBox.information(
                self,
                "Export 완료",
                f"xlsx로 저장했습니다.\n캠페인: {count}개\n파일: {path}",
            )
        except Exception as e:
            QMessageBox.critical(self, "Export 실패", str(e))



    # ---------------------------
    # 홍보곡 탭 - 홍보곡 관리 탭 (Import - C2부터 블록 파싱)
    # ---------------------------
    def import_promoted_xlsx(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "홍보곡 xlsx 선택",
            "",
            "Excel Files (*.xlsx);;All Files (*)",
        )
        if not path:
            return

        try:
            blocks = self._parse_promoted_xlsx_from_c2(path)
            if not blocks:
                QMessageBox.information(self, "Import", "xlsx에서 유효한 홍보곡 블록을 찾지 못했습니다.")
                return

            self.manageImportXlsxButton.setEnabled(False)
            self.manageSaveSongdataButton.setEnabled(False)
            QApplication.processEvents()

            inserted_campaigns, inserted_slots, skipped_slots = self._upsert_promoted_blocks_into_db(blocks)

            QMessageBox.information(
                self,
                "Import 완료",
                f"캠페인 반영: {inserted_campaigns}개\n슬롯 삽입: {inserted_slots}개\n슬롯 스킵: {skipped_slots}개",
            )

            # DB commit 변경 → 드롭다운 리로드(현재 선택 유지)
            self._reload_manage_promoted_dropdown(keep_current=True)

        except Exception as e:
            QMessageBox.critical(self, "Import 실패", str(e))
        finally:
            self.manageImportXlsxButton.setEnabled(True)
            self.manageSaveSongdataButton.setEnabled(True)

    def _parse_promoted_xlsx_from_c2(self, path: str) -> list[dict]:
        wb = load_workbook(path, data_only=True)
        ws = wb.active
        if ws is None:
            raise ValueError("시트가 C2부터 정확한지 확인하세요.")
        def _cell_text(r: int, c: int) -> str:
            
            v = ws.cell(r, c).value
            if v is None:
                return ""
            return str(v).strip()

        def _normalize_length(v) -> str:
            if v is None:
                return ""
            if isinstance(v, time):
                # 3:17(분:초)이 time으로 읽히면 03:17:00 형태 → hour를 분으로 사용
                return f"{v.hour}:{v.minute:02d}"
            s = str(v).strip()
            mm = re.match(r"^\s*(\d{1,3}):(\d{2})\s*$", s)
            if mm:
                return f"{int(mm.group(1))}:{int(mm.group(2)):02d}"
            return s

        max_row = ws.max_row or 0
        r = 2
        blocks: list[dict] = []

        while r <= max_row:
            title = _cell_text(r, 3)
            artist = _cell_text(r, 4)
            length_raw = ws.cell(r, 5).value
            vlink = self._normalize_songdata_vlink(_cell_text(r, 6))
            promo = _cell_text(r, 7)
            promo = self._normalize_promoted_promo_period_text(promo)

            if not (title or artist or length_raw or vlink or promo):
                r += 1
                continue

            if not title or not artist or not promo:
                r += 1
                continue

            length_text = _normalize_length(length_raw)
            note = _cell_text(r + 1, 7) if (r + 1) <= max_row else ""

            slots = []
            rr = r + 2
            while rr <= max_row:
                store = _cell_text(rr, 3)
                tlabel = _cell_text(rr, 4)
                order = _cell_text(rr, 5)
                if not (store or tlabel or order):
                    break
                slots.append((store, tlabel, order))
                rr += 1

            blocks.append(
                {
                    "title": title,
                    "artist": artist,
                    "length_text": length_text,
                    "vlink": vlink,
                    "promo_period_text": promo,
                    "note": note,
                    "slots": slots,
                }
            )

            r = rr + 1

        return blocks

    def _upsert_promoted_blocks_into_db(self, blocks: list[dict]) -> tuple[int, int, int]:
        inserted_campaigns = 0
        inserted_slots = 0
        skipped_slots = 0

        if not self.db.transaction():
            raise RuntimeError(f"DB transaction failed: {self.db.lastError().text()}")

        try:
            for b in blocks:
                title = (b["title"] or "").strip()
                artist = (b["artist"] or "").strip()
                promo = (b["promo_period_text"] or "").strip()
                length_text = (b.get("length_text") or "").strip()
                vlink = self._normalize_songdata_vlink(b.get("vlink"))
                note = (b.get("note") or "").strip()

                q = QSqlQuery(self.db)
                q.prepare(
                    """
                    SELECT campaign_id
                    FROM campaigns
                    WHERE title = ? AND artist = ? AND promo_period_text = ?
                    """
                )
                q.bindValue(0, title)
                q.bindValue(1, artist)
                q.bindValue(2, promo)
                if not q.exec():
                    raise RuntimeError(q.lastError().text())

                if q.next():
                    campaign_id = int(q.value(0))
                    qu = QSqlQuery(self.db)
                    qu.prepare(
                        """
                        UPDATE campaigns
                        SET length_text = ?, vlink = ?, note = ?
                        WHERE campaign_id = ?
                        """
                    )
                    qu.bindValue(0, length_text)
                    qu.bindValue(1, vlink)
                    qu.bindValue(2, note)
                    qu.bindValue(3, campaign_id)
                    if not qu.exec():
                        raise RuntimeError(qu.lastError().text())
                else:
                    qi = QSqlQuery(self.db)
                    start_iso, end_iso = parse_promo_period_text(promo)
                    qi.prepare("""
                        INSERT INTO campaigns (title, artist, length_text, vlink, promo_period_text, promo_start_date, promo_end_date, note)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """)
                    qi.bindValue(0, title)
                    qi.bindValue(1, artist)
                    qi.bindValue(2, length_text)
                    qi.bindValue(3, vlink)
                    qi.bindValue(4, promo)
                    qi.bindValue(5, start_iso)
                    qi.bindValue(6, end_iso)
                    qi.bindValue(7, note)
                    if not qi.exec():
                        raise RuntimeError(qi.lastError().text())
                    campaign_id = int(qi.lastInsertId())
                    inserted_campaigns += 1

                qd = QSqlQuery(self.db)
                qd.prepare("DELETE FROM campaign_slots WHERE campaign_id = ?")
                qd.bindValue(0, campaign_id)
                if not qd.exec():
                    raise RuntimeError(qd.lastError().text())

                qs_ins = QSqlQuery(self.db)
                qs_ins.prepare(
                    """
                    INSERT INTO campaign_slots (campaign_id, store_id, time_label, play_order, spans_midnight, note)
                    VALUES (?, ?, ?, ?, ?, NULL)
                    """
                )

                for store_name, time_label_raw, order_raw in b.get("slots", []):
                    store_name = (store_name or "").strip()
                    time_label_raw = (time_label_raw or "").strip()
                    order_raw = (order_raw or "").strip()

                    if not store_name or not time_label_raw or not order_raw:
                        skipped_slots += 1
                        continue

                    try:
                        play_order = int(order_raw)
                    except ValueError:
                        skipped_slots += 1
                        continue

                    qs = QSqlQuery(self.db)
                    qs.prepare("SELECT store_id FROM stores WHERE name = ?")
                    qs.bindValue(0, store_name)
                    if not qs.exec() or not qs.next():
                        skipped_slots += 1
                        continue
                    store_id = int(qs.value(0))

                    try:
                        norm, start_min, end_min, _dur, _exp = parse_time_label(time_label_raw)
                    except Exception:
                        skipped_slots += 1
                        continue

                    qt = QSqlQuery(self.db)
                    qt.prepare("SELECT 1 FROM time_blocks WHERE store_id = ? AND label = ?")
                    qt.bindValue(0, store_id)
                    qt.bindValue(1, norm)
                    if not qt.exec() or not qt.next():
                        skipped_slots += 1
                        continue

                    spans_midnight = 1 if end_min < start_min else 0

                    qs_ins.bindValue(0, campaign_id)
                    qs_ins.bindValue(1, store_id)
                    qs_ins.bindValue(2, norm)
                    qs_ins.bindValue(3, play_order)
                    qs_ins.bindValue(4, spans_midnight)

                    if not qs_ins.exec():
                        skipped_slots += 1
                        continue

                    inserted_slots += 1

            if not self.db.commit():
                raise RuntimeError(f"DB commit failed: {self.db.lastError().text()}")

        except Exception:
            self.db.rollback()
            raise

        return inserted_campaigns, inserted_slots, skipped_slots

    # ---------------------------
    # 홍보곡 탭 - 홍보곡 관리 탭 (Save - 편집 내용 커밋)
    # ---------------------------
    def save_manage_promoted_changes(self) -> None:
        cb = self.ManagePromotedSongDropdown
        campaign_id = cb.currentData()
        if not campaign_id:
            QMessageBox.information(self, "저장", "저장할 홍보곡이 없습니다.")
            return

        if self._manage_promoted_meta_model.rowCount() < 1:
            QMessageBox.warning(self, "저장", "메타 정보가 비어 있습니다.")
            return

        title = (self._manage_promoted_meta_model.item(0, 0).text() if self._manage_promoted_meta_model.item(0, 0) else "").strip()
        artist = (self._manage_promoted_meta_model.item(0, 1).text() if self._manage_promoted_meta_model.item(0, 1) else "").strip()
        length_text = (self._manage_promoted_meta_model.item(0, 2).text() if self._manage_promoted_meta_model.item(0, 2) else "").strip()
        vlink = self._normalize_songdata_vlink(
            (self._manage_promoted_meta_model.item(0, 3).text() if self._manage_promoted_meta_model.item(0, 3) else "").strip()
        )
        promo_period_text = (self._manage_promoted_meta_model.item(0, 4).text() if self._manage_promoted_meta_model.item(0, 4) else "").strip()
        note = (self._manage_promoted_meta_model.item(0, 5).text() if self._manage_promoted_meta_model.item(0, 5) else "").strip()
        # 길이(M:S) 정규화: M:S -> M:SS
        m = re.match(r"^\s*(\d{1,3})\s*:\s*(\d{1,2})\s*$", length_text)
        if m:
            length_text = f"{int(m.group(1))}:{int(m.group(2)):02d}"

        # 홍보기간 정규화 + start/end 날짜 갱신(만료 판정/정렬 안정화)
        promo_period_text = self._normalize_promoted_promo_period_text(promo_period_text)
        promo_start_date, promo_end_date = parse_promo_period_text(promo_period_text)


        if not title or not artist or not length_text or not promo_period_text or not promo_start_date or not promo_end_date:
            QMessageBox.warning(self, "저장", "제목/가수/길이/홍보기간은 비울 수 없습니다.")
            return

        rows: list[tuple[str, str, int, int]] = []
        seen = set()

        for r in range(self._manage_promoted_customer_model.rowCount()):
            store_name = (self._manage_promoted_customer_model.item(r, 0).text() if self._manage_promoted_customer_model.item(r, 0) else "").strip()
            tlabel_raw = (self._manage_promoted_customer_model.item(r, 1).text() if self._manage_promoted_customer_model.item(r, 1) else "").strip()
            order_raw = (self._manage_promoted_customer_model.item(r, 2).text() if self._manage_promoted_customer_model.item(r, 2) else "").strip()

            if not store_name and not tlabel_raw and not order_raw:
                continue

            if not store_name or not tlabel_raw or not order_raw:
                QMessageBox.warning(self, "저장", f"{r+1}행: 매장/시간/순서는 모두 입력해야 합니다.")
                return

            try:
                play_order = int(order_raw)
            except ValueError:
                QMessageBox.warning(self, "저장", f"{r+1}행: 순서는 정수여야 합니다.")
                return

            try:
                norm, start_min, end_min, _dur, _exp = parse_time_label(tlabel_raw)
            except Exception as e:
                QMessageBox.warning(self, "저장", f"{r+1}행: 시간 형식이 올바르지 않습니다. ({e})")
                return

            spans_midnight = 1 if end_min < start_min else 0

            key = (store_name, norm, play_order)
            if key in seen:
                QMessageBox.warning(self, "저장", f"{r+1}행: 중복된 (매장,시간,순서) 항목이 있습니다.")
                return
            seen.add(key)

            rows.append((store_name, norm, play_order, spans_midnight))

        if not self.db.transaction():
            QMessageBox.critical(self, "저장", f"DB transaction failed: {self.db.lastError().text()}")
            return

        try:
            qu = QSqlQuery(self.db)
            qu.prepare(
                """
                UPDATE campaigns
                SET title = ?, artist = ?, length_text = ?, vlink = ?, promo_period_text = ?, promo_start_date = ?, promo_end_date = ?, note = ?
                WHERE campaign_id = ?
                """
            )
            qu.bindValue(0, title)
            qu.bindValue(1, artist)
            qu.bindValue(2, length_text)
            qu.bindValue(3, vlink)
            qu.bindValue(4, promo_period_text)
            qu.bindValue(5, promo_start_date)
            qu.bindValue(6, promo_end_date)
            qu.bindValue(7, note)
            qu.bindValue(8, int(campaign_id))
            if not qu.exec():
                raise RuntimeError(qu.lastError().text())

            qd = QSqlQuery(self.db)
            qd.prepare("DELETE FROM campaign_slots WHERE campaign_id = ?")
            qd.bindValue(0, int(campaign_id))
            if not qd.exec():
                raise RuntimeError(qd.lastError().text())

            qi = QSqlQuery(self.db)
            qi.prepare(
                """
                INSERT INTO campaign_slots (campaign_id, store_id, time_label, play_order, spans_midnight, note)
                VALUES (?, ?, ?, ?, ?, NULL)
                """
            )

            for (store_name, time_label, play_order, spans_midnight) in rows:
                qs = QSqlQuery(self.db)
                qs.prepare("SELECT store_id FROM stores WHERE name = ?")
                qs.bindValue(0, store_name)
                if not qs.exec() or not qs.next():
                    raise RuntimeError(f"stores에 존재하지 않는 매장입니다: {store_name}")
                store_id = int(qs.value(0))

                qt = QSqlQuery(self.db)
                qt.prepare("SELECT 1 FROM time_blocks WHERE store_id = ? AND label = ?")
                qt.bindValue(0, store_id)
                qt.bindValue(1, time_label)
                if not qt.exec() or not qt.next():
                    raise RuntimeError(f"time_blocks에 존재하지 않는 시간대입니다: {store_name} / {time_label}")

                qi.bindValue(0, int(campaign_id))
                qi.bindValue(1, store_id)
                qi.bindValue(2, time_label)
                qi.bindValue(3, int(play_order))
                qi.bindValue(4, int(spans_midnight))

                if not qi.exec():
                    raise RuntimeError(qi.lastError().text())

            if not self.db.commit():
                raise RuntimeError(self.db.lastError().text())

            QMessageBox.information(self, "저장", "저장 완료")
            self._reload_manage_promoted_dropdown(keep_current=True)

        except Exception as e:
            self.db.rollback()
            QMessageBox.critical(self, "저장 실패", str(e))
    
    # ---------------------------
    # 홍보곡 탭 - 홍보곡 추가 탭 (테이블 구성)
    # ---------------------------
    def _setup_insert_promoted_list(self) -> None:
        """AddPromotedSongTab의 insertPromotedList(QTableView) 초기화."""
        self._insert_promoted_model = QStandardItemModel(0, 2, self)
        self._insert_promoted_model.setHorizontalHeaderLabels(["선택", "홍보곡"])
        self.insertPromotedList.setModel(self._insert_promoted_model)

        # 텍스트 편집은 비활성 (체크박스 토글은 Qt의 기본 delegate 동작으로 처리)
        self.insertPromotedList.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.insertPromotedList.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.insertPromotedList.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)

        header = self.insertPromotedList.horizontalHeader()
        try:
            header.setStretchLastSection(True)
        except Exception:
            pass

    def _reload_insert_promoted_list(self) -> None:
        """insertPromotedList에 campaigns 전체를 채운다.

        표 형태:
          [체크박스] | "{title} / {artist} / {promo_period_text}"
        """
        m = getattr(self, "_insert_promoted_model", None)
        if m is None:
            return
        
        m.removeRows(0, m.rowCount())

        q = QSqlQuery(self.db)
        ok = q.exec(
            """
            SELECT campaign_id, title, artist, promo_period_text, promo_end_date
            FROM campaigns
            ORDER BY title, artist, promo_period_text, campaign_id
            """
        )
        if not ok:
            # DB 오류가 있으면 빈 표로 유지
            return

        rows: list[tuple[int, str, str, str, object, bool]] = []
        while q.next():
            cid = int(q.value(0))
            title = (q.value(1) or "").strip()
            artist = (q.value(2) or "").strip()
            promo = (q.value(3) or "").strip()
            promo_end = q.value(4)
            promo_end = q.value(4)
            expired = self._is_campaign_expired(promo, promo_end)
            rows.append((cid, title, artist, promo, promo_end, expired))

        if not rows:
            return

        # 정렬 기준: (진행중 우선) + 기존 기준(title/artist/promo_period_text)을 유지
        # - SQL의 ORDER BY(title/artist/promo_period_text/campaign_id) 결과를 먼저 받고
        # - Python stable sort로 만료(홍보 종료)만 뒤로 보낸다.
        rows.sort(key=lambda x: (1 if x[5] else 0))

        for n, (cid, title, artist, promo, _promo_end, expired) in enumerate(rows, start=1):
            suffix = " [홍보 종료]" if expired else ""
            label = f"{n}. {title} / {artist} / {promo}{suffix}"

            it_check = QStandardItem()
            it_check.setCheckable(True)
            it_check.setCheckState(Qt.CheckState.Unchecked)
            it_check.setEditable(False)
            it_check.setData(cid, Qt.ItemDataRole.UserRole)

            it_label = QStandardItem(label)
            it_label.setEditable(False)
            it_label.setData(cid, Qt.ItemDataRole.UserRole)

            m.appendRow([it_check, it_label])

        # 가독성: 체크박스 열은 최소폭, 마지막 열은 늘림
        try:
            self.insertPromotedList.resizeColumnsToContents()
            self.insertPromotedList.setColumnWidth(0, 60)
        except Exception:
            pass

    # ---------------------------
    # 홍보곡 탭 - 홍보곡 추가 탭 (버튼: 모두 선택/해제)
    # ---------------------------
    def _setup_insert_promoted_bulk_buttons(self) -> None:
        """insertPromotedIntoListButton 옆에 '모두 선택/모두 해제' 버튼을 동적으로 생성."""
        # 중복 생성 방지
        if hasattr(self, "insertPromotedSelectAllButton") and hasattr(self, "insertPromotedDeselectAllButton"):
            return

        if not hasattr(self, "insertPromotedIntoListButton"):
            return

        parent = self.insertPromotedIntoListButton.parentWidget() or getattr(self, "AddPromotedSongTab", self)

        btn_all = QPushButton(parent)
        btn_all.setObjectName("insertPromotedSelectAllButton")
        btn_all.setText("모두 선택")

        btn_none = QPushButton(parent)
        btn_none.setObjectName("insertPromotedDeselectAllButton")
        btn_none.setText("모두 해제")

        self.insertPromotedSelectAllButton = btn_all
        self.insertPromotedDeselectAllButton = btn_none

        # UI 배치: insertPromotedIntoListButton 바로 왼쪽에 삽입
        layout = getattr(self, "horizontalLayout_10", None)
        try:
            if layout is not None and hasattr(layout, "insertWidget"):
                idx = layout.indexOf(self.insertPromotedIntoListButton)
                if idx < 0:
                    layout.addWidget(btn_all)
                    layout.addWidget(btn_none)
                else:
                    layout.insertWidget(idx, btn_all)
                    layout.insertWidget(idx + 1, btn_none)
            elif layout is not None and hasattr(layout, "addWidget"):
                layout.addWidget(btn_all)
                layout.addWidget(btn_none)
        except Exception:
            # 레이아웃 접근 실패 시: 최소한 버튼 자체는 생성하되 기능은 유지
            pass

        btn_all.clicked.connect(lambda: self._set_insert_promoted_all_checkstate(Qt.CheckState.Checked))
        btn_none.clicked.connect(lambda: self._set_insert_promoted_all_checkstate(Qt.CheckState.Unchecked))

    def _set_insert_promoted_all_checkstate(self, state: Qt.CheckState) -> None:
        """insertPromotedList의 모든 행 체크박스를 일괄 변경."""
        m = getattr(self, "_insert_promoted_model", None)
        if m is None or m.columnCount() < 1:
            return

        for r in range(m.rowCount()):
            it = m.item(r, 0)
            if it is None or not it.isCheckable():
                continue
            it.setCheckState(state)
    
    def _setup_insert_promoted_into_list_button(self) -> None:
        """홍보곡 추가 탭의 '삽입' 버튼 시그널 연결(중복 연결 방지)."""
        if not hasattr(self, "insertPromotedIntoListButton"):
            return
        if getattr(self, "_insert_promoted_into_list_connected", False):
            return

        self.insertPromotedIntoListButton.clicked.connect(self._on_insert_promoted_into_list_clicked)
        self._insert_promoted_into_list_connected = True

    def _on_insert_promoted_into_list_clicked(self) -> None:
        """체크된 campaigns의 곡을 campaign_slots → time_blocks(current_playlist_items)에 반영."""
        m = getattr(self, "_insert_promoted_model", None)
        if m is None:
            QMessageBox.warning(self, "홍보곡 추가", "홍보곡 목록이 아직 준비되지 않았습니다.")
            return

        # 1) 체크된 campaign_id 수집
        campaign_ids: list[int] = []
        for r in range(m.rowCount()):
            it = m.item(r, 0)
            if it is None or not it.isCheckable():
                continue
            if it.checkState() != Qt.CheckState.Checked:
                continue
            cid = it.data(Qt.ItemDataRole.UserRole)
            if cid is None:
                continue
            try:
                campaign_ids.append(int(cid))
            except Exception:
                continue

        if not campaign_ids:
            QMessageBox.information(self, "홍보곡 추가", "체크된 홍보곡이 없습니다.")
            return

        if not self.db.isOpen():
            QMessageBox.critical(self, "홍보곡 추가 실패", "DB가 열려있지 않습니다.")
            return

        if not self.db.transaction():
            QMessageBox.critical(self, "홍보곡 추가 실패", f"DB 트랜잭션 시작 실패: {self.db.lastError().text()}")
            return

        applied = 0
        skipped = 0

        try:
            for campaign_id in campaign_ids:
                # 2) campaigns 메타 조회 (track_id 있으면 우선 사용)
                qc = QSqlQuery(self.db)
                qc.prepare(
                    """
                    SELECT track_id, title, artist, length_text, COALESCE(vlink, '')
                    FROM campaigns
                    WHERE campaign_id = ?
                    """
                )
                qc.addBindValue(campaign_id)
                if not qc.exec() or not qc.next():
                    skipped += 1
                    continue

                track_id = qc.value(0)
                title = (qc.value(1) or "").strip()
                artist = (qc.value(2) or "").strip()
                length_text = (qc.value(3) or "").strip()
                vlink = self._normalize_songdata_vlink(qc.value(4))
                
                track_id_i: int | None = None
                try:
                    if track_id is not None:
                        track_id_i = int(track_id)
                except Exception:
                    track_id_i = None

                # 3) track_id 없으면 tracks에 매핑(생성) 후 campaigns.track_id 업데이트(옵션)
                if track_id_i is None:
                    length_sec = self._parse_length_text_to_sec(length_text) if length_text else None
                    track_id_i = int(
                        self._get_or_create_track_id(
                            title,
                            artist,
                            length_text,
                            length_sec,
                            vlink=vlink,
                            sync_vlink=bool(vlink),
                        )
                    )
                    
                    qu = QSqlQuery(self.db)
                    qu.prepare("UPDATE campaigns SET track_id = ? WHERE campaign_id = ? AND track_id IS NULL;")
                    qu.addBindValue(track_id_i)
                    qu.addBindValue(campaign_id)
                    qu.exec()  # 실패해도 핵심 동작과 무관하므로 무시
                elif vlink:
                    qu = QSqlQuery(self.db)
                    qu.prepare("UPDATE tracks SET vlink = ? WHERE track_id = ?;")
                    qu.addBindValue(vlink)
                    qu.addBindValue(track_id_i)
                    qu.exec()

                # 4) campaign_slots → time_blocks(block_id) 조인 후 current_playlist_items 반영
                qs = QSqlQuery(self.db)
                qs.prepare(
                    """
                    SELECT tb.block_id, tb.expected_song_count, cs.play_order
                    FROM campaign_slots cs
                    JOIN time_blocks tb
                      ON tb.store_id = cs.store_id AND tb.label = cs.time_label
                    WHERE cs.campaign_id = ?
                    ORDER BY tb.store_id, tb.sort_key, cs.play_order
                    """
                )
                qs.addBindValue(campaign_id)
                if not qs.exec():
                    skipped += 1
                    continue

                while qs.next():
                    block_id = qs.value(0)
                    expected = qs.value(1)
                    play_order = qs.value(2)

                    try:
                        block_id_i = int(block_id)
                        play_order_i = int(play_order)
                        expected_i = int(expected) if expected is not None else None
                    except Exception:
                        skipped += 1
                        continue

                    if expected_i is not None and play_order_i > expected_i:
                        skipped += 1
                        continue

                    qi = QSqlQuery(self.db)
                    qi.prepare(
                        """
                        INSERT OR REPLACE INTO current_playlist_items(block_id, position, track_id)
                        VALUES (?, ?, ?)
                        """
                    )
                    qi.addBindValue(block_id_i)
                    qi.addBindValue(play_order_i)
                    qi.addBindValue(track_id_i)

                    if not qi.exec():
                        skipped += 1
                        continue

                    applied += 1

            if not self.db.commit():
                raise RuntimeError(self.db.lastError().text())

            QMessageBox.information(self, "홍보곡 추가", f"완료: {applied}개 슬롯 반영\n(스킵: {skipped}개)")
        except Exception as e:
            self.db.rollback()
            QMessageBox.critical(self, "홍보곡 추가 실패", str(e))
    
    
    # ---------------------------
    # 홍보곡 탭 - 곡 사용 매장 찾기 탭 (요청 리스트: 제목/가수, Ctrl+C/V)
    # ---------------------------
    def _setup_find_where_song_used_req_table(self) -> None:
        """FindSongTab의 findWhereSongUsedReqList를 2열 입력 테이블로 구성한다.

        - proto.py에서는 QListView로 되어 있으므로, proto_app.py에서 QTableView로 교체한다.
        - 엑셀처럼 Ctrl+C / Ctrl+V (TSV) 복사/붙여넣기 지원
        - 마지막에 항상 1줄의 빈 행을 유지하여 가변 행 입력이 가능하게 한다.
        """

        # 이미 교체가 끝난 경우(중복 세팅 방지)
        if isinstance(getattr(self, "findWhereSongUsedReqList", None), QTableView) and hasattr(
            self, "_find_where_song_used_req_model"
        ):
            return

        old = getattr(self, "findWhereSongUsedReqList", None)
        if old is None:
            return

        parent = old.parentWidget()
        layout = getattr(self, "verticalLayout_10", None)
        if layout is None and parent is not None:
            layout = parent.layout()
        if layout is None:
            return

        insert_at = layout.indexOf(old)

        # 기존 QListView 제거(레이아웃에서 분리 후 숨김)
        try:
            layout.removeWidget(old)
        except Exception:
            pass
        try:
            old.setObjectName("_findWhereSongUsedReqList_old")
            old.hide()
            old.setParent(None)
        except Exception:
            pass

        tv = QTableView(parent if isinstance(parent, QWidget) else None)
        tv.setObjectName("findWhereSongUsedReqList")

        m = QStandardItemModel(0, 2, tv)
        m.setHorizontalHeaderLabels(["제목", "가수"])
        tv.setModel(m)

        tv.setEditTriggers(
            QAbstractItemView.EditTrigger.DoubleClicked
            | QAbstractItemView.EditTrigger.SelectedClicked
            | QAbstractItemView.EditTrigger.EditKeyPressed
        )
        tv.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        tv.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)

        try:
            tv.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        except Exception:
            pass

        # 모델/필터 연결
        self._find_where_song_used_req_model = m
        self._suspend_find_where_song_used_req_signals = False
        
        # DB에 저장된 마지막 입력(임시 저장)을 복원
        self._load_find_where_song_used_req_draft()
        
        self._find_where_song_used_req_cp_filter = TSVCopyPasteFilter(
            tv,
            self._paste_into_find_where_song_used_req_table,
            lambda: self._copy_table_selection_to_clipboard(tv, m),
        )
        tv.installEventFilter(self._find_where_song_used_req_cp_filter)
        
        self._find_where_song_used_req_delete_filter = PutTableDeleteClearFilter(
            tv,
            self._clear_find_where_song_used_req_selection,
        )
        tv.installEventFilter(self._find_where_song_used_req_delete_filter)

        m.itemChanged.connect(self._on_find_where_song_used_req_model_changed)
        self._ensure_find_where_song_used_req_trailing_blank()
        
        # 레이아웃에 삽입
        if insert_at >= 0:
            layout.insertWidget(insert_at, tv)
        else:
            layout.addWidget(tv)

        # 앞으로는 table을 findWhereSongUsedReqList로 사용
        self.findWhereSongUsedReqList = tv

    def _on_find_where_song_used_req_model_changed(self, _item: QStandardItem) -> None:
        if getattr(self, "_suspend_find_where_song_used_req_signals", False):
            return
        self._ensure_find_where_song_used_req_trailing_blank()
        self._save_find_where_song_used_req_draft()

    def _find_where_song_used_req_insert_blank_row(self, row: int) -> None:
        m = self._find_where_song_used_req_model
        m.insertRow(row)
        for c in range(m.columnCount()):
            m.setItem(row, c, QStandardItem(""))

    def _ensure_find_where_song_used_req_trailing_blank(self) -> None:
        m = self._find_where_song_used_req_model
        if m.rowCount() == 0:
            self._suspend_find_where_song_used_req_signals = True
            try:
                self._find_where_song_used_req_insert_blank_row(0)
            finally:
                self._suspend_find_where_song_used_req_signals = False
            return

        if not self._is_find_where_song_used_req_row_empty(m.rowCount() - 1):
            self._suspend_find_where_song_used_req_signals = True
            try:
                self._find_where_song_used_req_insert_blank_row(m.rowCount())
            finally:
                self._suspend_find_where_song_used_req_signals = False

    def _is_find_where_song_used_req_row_empty(self, row: int) -> bool:
        m = self._find_where_song_used_req_model
        if row < 0 or row >= m.rowCount():
            return True
        for c in range(m.columnCount()):
            it = m.item(row, c)
            if (it.text() if it else "").strip():
                return False
        return True

    def _paste_into_find_where_song_used_req_table(self) -> None:
        """findWhereSongUsedReqList(요청 테이블)에 TSV 붙여넣기."""
        text = (QApplication.clipboard().text() or "").strip("\n\r")
        if not text.strip():
            return

        rows = [r for r in text.splitlines() if r is not None]
        data = [r.split("\t") for r in rows]

        # 헤더 자동 스킵
        if data and len(data[0]) >= 2:
            h0 = (data[0][0] or "").strip()
            h1 = (data[0][1] or "").strip()
            if h0 in ("제목", "title", "Title") and h1 in ("가수", "artist", "Artist"):
                data = data[1:]

        tv = self.findWhereSongUsedReqList
        m = self._find_where_song_used_req_model

        sel = tv.selectionModel()
        if sel and sel.hasSelection():
            start = sel.selectedIndexes()[0]
            sr, sc = start.row(), start.column()
        else:
            sr, sc = 0, 0

        self._suspend_find_where_song_used_req_signals = True
        try:
            for r, row in enumerate(data):
                tr = sr + r
                while m.rowCount() <= tr:
                    self._find_where_song_used_req_insert_blank_row(m.rowCount())

                # 2열(제목/가수)만 사용
                for c in range(2):
                    tc = sc + c
                    if tc >= 2:
                        continue
                    val = (row[c] if c < len(row) else "")
                    it = m.item(tr, tc)
                    if it is None:
                        it = QStandardItem("")
                        m.setItem(tr, tc, it)
                    it.setText((val or "").strip())
        finally:
            self._suspend_find_where_song_used_req_signals = False

        self._ensure_find_where_song_used_req_trailing_blank()
        self._save_find_where_song_used_req_draft()

    # ---------------------------
    # 홍보곡 탭 - 곡 사용 매장 찾기 탭 (요청 리스트 임시 저장)
    # ---------------------------
    def _load_find_where_song_used_req_draft(self) -> None:
        """DB에서 findWhereSongUsedReqList의 마지막 입력을 복원한다."""
        m = getattr(self, "_find_where_song_used_req_model", None)
        if m is None:
            return

        q = QSqlQuery(self.db)
        if not q.exec("SELECT tsv_text FROM find_where_song_used_req_draft WHERE id = 1;"):
            # 임시 기능이므로, 실패해도 앱을 중단하지 않는다.
            return

        if not q.next():
            return

        tsv = (q.value(0) or "").strip("\n\r")
        if not tsv.strip():
            return

        rows = []
        for line in tsv.splitlines():
            cols = line.split("\t")
            title = (cols[0] if len(cols) >= 1 else "").strip()
            artist = (cols[1] if len(cols) >= 2 else "").strip()
            if not (title or artist):
                continue
            rows.append((title, artist))

        if not rows:
            return

        self._suspend_find_where_song_used_req_signals = True
        try:
            # 기존 입력 제거 (헤더는 유지)
            if m.rowCount() > 0:
                m.removeRows(0, m.rowCount())

            for r, (title, artist) in enumerate(rows):
                m.insertRow(r)
                m.setItem(r, 0, QStandardItem(title))
                m.setItem(r, 1, QStandardItem(artist))
        finally:
            self._suspend_find_where_song_used_req_signals = False

    def _save_find_where_song_used_req_draft(self) -> None:
        """현재 findWhereSongUsedReqList 입력을 DB에 저장한다."""
        m = getattr(self, "_find_where_song_used_req_model", None)
        if m is None:
            return

        lines: list[str] = []
        for r in range(m.rowCount()):
            # trailing blank 포함한 완전 빈 행은 저장하지 않는다.
            if self._is_find_where_song_used_req_row_empty(r):
                continue

            t_it = m.item(r, 0)
            a_it = m.item(r, 1)
            title = (t_it.text() if t_it else "").replace("\t", " ").replace("\n", " ").replace("\r", " ").strip()
            artist = (a_it.text() if a_it else "").replace("\t", " ").replace("\n", " ").replace("\r", " ").strip()

            if not (title or artist):
                continue
            lines.append(f"{title}\t{artist}")

        tsv = "\n".join(lines)

        q = QSqlQuery(self.db)
        q.prepare(
            """
            INSERT INTO find_where_song_used_req_draft (id, tsv_text, updated_at)
            VALUES (1, :tsv_text, datetime('now','localtime'))
            ON CONFLICT(id) DO UPDATE SET
              tsv_text = excluded.tsv_text,
              updated_at = excluded.updated_at;
            """
        )
        q.bindValue(":tsv_text", tsv)
        q.exec()
    
    def _clear_find_where_song_used_req_selection(self) -> None:
        """Delete/Backspace로 선택된 셀을 엑셀처럼 일괄 비우기."""
        tv = getattr(self, "findWhereSongUsedReqList", None)
        m = getattr(self, "_find_where_song_used_req_model", None)
        if tv is None or m is None:
            return

        sel = tv.selectionModel()
        if sel is None:
            return

        indexes = sel.selectedIndexes()
        if not indexes:
            return

        self._suspend_find_where_song_used_req_signals = True
        try:
            for idx in indexes:
                if not idx.isValid():
                    continue
                r, c = idx.row(), idx.column()
                if r < 0 or c < 0 or r >= m.rowCount() or c >= m.columnCount():
                    continue
                it = m.item(r, c)
                if it is None:
                    it = QStandardItem("")
                    m.setItem(r, c, it)
                else:
                    it.setText("")
        finally:
            self._suspend_find_where_song_used_req_signals = False

        self._ensure_find_where_song_used_req_trailing_blank()
        self._save_find_where_song_used_req_draft()

    # ---------------------------
    # 홍보곡 탭 - 곡 사용 매장 찾기 탭 (결과 리스트 출력 / 조회 버튼)
    # ---------------------------
    def _setup_find_where_song_used_result_table(self) -> None:
        """FindSongTab의 findWhereSongUsedResultList를 5열 결과 테이블로 구성한다.

        - proto.py에서는 QListView로 되어 있으므로, proto_app.py에서 QTableView로 교체한다.
        - 결과는 사용자가 임의 수정할 수 없게 한다.
        - '시트 형태' 출력을 위해 Qt의 헤더(row/column header)는 숨기고, 모델 내부에 제목행을 직접 출력한다.
        """

        if isinstance(getattr(self, "findWhereSongUsedResultList", None), QTableView) and hasattr(
            self, "_find_where_song_used_result_model"
        ):
            return

        old = getattr(self, "findWhereSongUsedResultList", None)
        if old is None:
            return

        parent = old.parentWidget()
        layout = getattr(self, "horizontalLayout_11", None)
        if layout is None and parent is not None:
            layout = parent.layout()
        if layout is None:
            return

        insert_at = layout.indexOf(old)

        # 기존 QListView 제거(레이아웃에서 분리 후 숨김)
        try:
            layout.removeWidget(old)
        except Exception:
            pass
        try:
            old.setObjectName("_findWhereSongUsedResultList_old")
            old.hide()
            old.setParent(None)
        except Exception:
            pass

        tv = QTableView(parent if isinstance(parent, QWidget) else None)
        tv.setObjectName("findWhereSongUsedResultList")

        m = QStandardItemModel(0, 5, tv)
        # 헤더는 숨길 것이므로 라벨은 필요 없다.
        tv.setModel(m)

        tv.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        tv.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        tv.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        
        # Ctrl+C로 선택 영역을 TSV로 복사(엑셀처럼)
        self._find_where_song_used_result_cp_filter = TSVCopyPasteFilter(
            tv,
            lambda: None,
            lambda: self._copy_table_selection_to_clipboard(tv, m),
        )
        tv.installEventFilter(self._find_where_song_used_result_cp_filter)

        try:
            tv.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
            tv.horizontalHeader().hide()
            tv.verticalHeader().hide()
        except Exception:
            pass

        self._find_where_song_used_result_model = m
        self.findWhereSongUsedResultList = tv

        # 레이아웃에 삽입
        if insert_at >= 0:
            layout.insertWidget(insert_at, tv)
        else:
            layout.addWidget(tv)
            
        try:
            layout.setStretch(0, 3)
            res_idx = insert_at if insert_at >= 0 else layout.indexOf(tv)
            if res_idx >= 0:
                layout.setStretch(res_idx, 7)
        except Exception:
            pass

    def _get_find_where_song_used_requests(self) -> list[tuple[str, str]]:
        """요청 테이블(findWhereSongUsedReqList)에서 (title, artist) 목록을 가져온다."""
        m = getattr(self, "_find_where_song_used_req_model", None)
        if m is None:
            return []

        reqs: list[tuple[str, str]] = []
        for r in range(m.rowCount()):
            t_it = m.item(r, 0)
            a_it = m.item(r, 1)
            title = (t_it.text() if t_it else "").strip()
            artist = (a_it.text() if a_it else "").strip()

            if not (title or artist):
                continue
            reqs.append((title, artist))
        return reqs

    def _run_find_where_song_used_query(self) -> None:
        """findWhereSongUsedButton 클릭 시: 요청(제목/가수) 기반으로 사용 매장/시간대를 검색하고 결과 시트를 출력."""
        # 결과 테이블이 아직 교체되지 않았다면 교체
        if hasattr(self, "findWhereSongUsedResultList") and not hasattr(self, "_find_where_song_used_result_model"):
            self._setup_find_where_song_used_result_table()

        tv = getattr(self, "findWhereSongUsedResultList", None)
        rm = getattr(self, "_find_where_song_used_result_model", None)
        if tv is None or rm is None:
            return

        reqs = self._get_find_where_song_used_requests()
        if not reqs:
            rm.removeRows(0, rm.rowCount())
            tv.clearSpans()
            self._append_find_where_song_used_message("요청이 비어있습니다. 제목/가수를 입력하세요.")
            return

        # block_id 단위로 중복 제거하면서 수집
        blocks: list[tuple[str, int, str, int, int]] = []  # (store_name, sort_key, label, expected_song_count, block_id)
        seen_block_ids: set[int] = set()

        for (title, artist) in reqs:
            q = QSqlQuery(self.db)
            sql = (
                """
                SELECT DISTINCT s.name, tb.sort_key, tb.label, tb.expected_song_count, tb.block_id
                FROM current_playlist_items cpi
                JOIN tracks t ON t.track_id = cpi.track_id
                JOIN time_blocks tb ON tb.block_id = cpi.block_id
                JOIN stores s ON s.store_id = tb.store_id
                WHERE 1=1
                """
            )
            conds = []
            params = []

            if title:
                conds.append("AND t.title = ? COLLATE NOCASE")
                params.append(title)
            if artist:
                conds.append("AND t.artist = ? COLLATE NOCASE")
                params.append(artist)

            sql += "\n".join(conds) + "\nORDER BY s.name, tb.sort_key;"

            if not q.prepare(sql):
                continue
            for i, p in enumerate(params):
                q.bindValue(i, p)
            if not q.exec():
                continue

            while q.next():
                store_name = (q.value(0) or "").strip()
                sort_key = int(q.value(1)) if q.value(1) is not None else 0
                label = (q.value(2) or "").strip()
                expected = int(q.value(3)) if q.value(3) is not None else 0
                try:
                    block_id = int(q.value(4))
                except Exception:
                    continue

                if block_id in seen_block_ids:
                    continue
                seen_block_ids.add(block_id)
                blocks.append((store_name, sort_key, label, expected, block_id))

        blocks.sort(key=lambda x: (x[0], x[1], x[2], x[4]))

        rm.removeRows(0, rm.rowCount())
        tv.clearSpans()

        if not blocks:
            self._append_find_where_song_used_message("검색 결과 없음")
            return

        for bi, (store_name, _sort_key, time_label, expected_count, block_id) in enumerate(blocks):
            # [매장 이름, 5칸 병합]
            store_row = rm.rowCount()
            rm.insertRow(store_row)
            self._set_find_where_song_used_result_item(store_row, 0, store_name)
            for c in range(1, 5):
                self._set_find_where_song_used_result_item(store_row, c, "")
            tv.setSpan(store_row, 0, 1, 5)
            self._style_find_where_song_used_store_row(store_row)
            
            # 컬럼 헤더(모델 내부에 출력)
            header_row = rm.rowCount()
            rm.insertRow(header_row)
            self._set_find_where_song_used_result_item(header_row, 0, "재생 시간대")
            self._set_find_where_song_used_result_item(header_row, 1, "제목명")
            self._set_find_where_song_used_result_item(header_row, 2, "가수명")
            self._set_find_where_song_used_result_item(header_row, 3, "길이")
            self._set_find_where_song_used_result_item(header_row, 4, "vlink")

            # 블록별 플레이리스트 아이템 조회
            items_by_pos: dict[int, tuple[str, str, str, str]] = {}
            qi = QSqlQuery(self.db)
            qi.prepare(
                """
                SELECT cpi.position, t.title, t.artist, COALESCE(t.length_text,''), COALESCE(t.vlink, '')
                FROM current_playlist_items cpi
                JOIN tracks t ON t.track_id = cpi.track_id
                WHERE cpi.block_id = ?
                ORDER BY cpi.position
                """
            )
            qi.bindValue(0, int(block_id))
            if qi.exec():
                while qi.next():
                    try:
                        pos = int(qi.value(0))
                    except Exception:
                        continue
                    title_v = (qi.value(1) or "").strip()
                    artist_v = (qi.value(2) or "").strip()
                    length_v = (qi.value(3) or "").strip()
                    vlink_v = (qi.value(4) or "").strip()
                    items_by_pos[pos] = (title_v, artist_v, length_v, vlink_v)

            # 기대 곡 수가 0이면, 실제 데이터 기반으로만 출력
            if expected_count is None or int(expected_count) <= 0:
                expected_count = max(items_by_pos.keys(), default=0)

            start_row = rm.rowCount()
            for pos in range(1, int(expected_count) + 1):
                r = rm.rowCount()
                rm.insertRow(r)
                if pos == 1:
                    self._set_find_where_song_used_result_item(r, 0, time_label)
                else:
                    self._set_find_where_song_used_result_item(r, 0, "")

                title_v, artist_v, length_v, vlink_v = items_by_pos.get(pos, ("", "", "", ""))
                self._set_find_where_song_used_result_item(r, 1, title_v)
                self._set_find_where_song_used_result_item(r, 2, artist_v)
                self._set_find_where_song_used_result_item(r, 3, length_v)
                self._set_find_where_song_used_result_item(r, 4, vlink_v)
                
            if expected_count and expected_count > 0:
                tv.setSpan(start_row, 0, int(expected_count), 1)

            # 블록 간 가독성: 1줄 빈 행
            if bi != len(blocks) - 1:
                spacer_row = rm.rowCount()
                rm.insertRow(spacer_row)
                for c in range(4):
                    self._set_find_where_song_used_result_item(spacer_row, c, "")

        try:
            tv.scrollToTop()
        except Exception:
            pass

    def _append_find_where_song_used_message(self, message: str) -> None:
        """결과 테이블에 단일 메시지를 표시한다."""
        tv = getattr(self, "findWhereSongUsedResultList", None)
        rm = getattr(self, "_find_where_song_used_result_model", None)
        if tv is None or rm is None:
            return

        rm.removeRows(0, rm.rowCount())
        tv.clearSpans()

        r = 0
        rm.insertRow(r)
        self._set_find_where_song_used_result_item(r, 0, (message or "").strip())
        for c in range(1, 4):
            self._set_find_where_song_used_result_item(r, c, "")
        tv.setSpan(r, 0, 1, 4)

    def _set_find_where_song_used_result_item(self, row: int, col: int, text: str) -> None:
        """결과 모델 셀에 값을 넣고(항상 read-only), 표준 플래그를 부여."""
        rm = self._find_where_song_used_result_model
        it = rm.item(row, col)
        if it is None:
            it = QStandardItem("")
            rm.setItem(row, col, it)
        it.setText(text or "")
        it.setFlags(Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled)

    def _style_find_where_song_used_store_row(self, row: int) -> None:
        """결과 테이블에서 '매장 이름' 행을 강조 표시한다."""
        rm = getattr(self, "_find_where_song_used_result_model", None)
        if rm is None:
            return

        # 원하는 강조 스타일은 여기서 조정
        bg = QBrush(QColor(115, 115, 115))  # 연한 배경색
        for c in range(4):  # span(4칸)이라 0~3열 모두 적용(가장 안전)
            it = rm.item(row, c)
            if it is None:
                it = QStandardItem("")
                rm.setItem(row, c, it)

            f = it.font()
            f.setBold(True)
            it.setFont(f)

            it.setBackground(bg)
            it.setTextAlignment(Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft)

    # ---------------------------
    # 홍보곡 탭 - 홍보곡 결과 탭 (요청 메타 입력: 제목/가수/홍보 기간)
    # ---------------------------
    def _setup_promoted_song_result_req_meta_table(self) -> None:
        """promotedSongResultReqMetaList를 1행 3열(제목/가수/홍보 기간) 입력 테이블로 초기화한다.

        - 셀 직접 편집 가능
        - Ctrl+V TSV 붙여넣기(시트 복사) 지원
        - 마지막 입력값 임시 저장/복원(DB)
        """
        tv = getattr(self, "promotedSongResultReqMetaList", None)
        if tv is None or not isinstance(tv, QTableView):
            return

        # 중복 초기화 방지
        if getattr(self, "_promoted_song_result_req_meta_model", None) is not None:
            return

        m = QStandardItemModel(1, 3, tv)
        m.setHorizontalHeaderLabels(["제목", "가수", "홍보 기간"])

        for c in range(3):
            it = QStandardItem("")
            it.setEditable(True)
            m.setItem(0, c, it)

        tv.setModel(m)
        tv.setEditTriggers(
            tv.EditTrigger.DoubleClicked
            | tv.EditTrigger.SelectedClicked
            | tv.EditTrigger.EditKeyPressed
        )
        tv.setSelectionBehavior(tv.SelectionBehavior.SelectItems)
        tv.setSelectionMode(tv.SelectionMode.ExtendedSelection)

        try:
            tv.verticalHeader().setVisible(False)
        except Exception:
            pass

        try:
            header = tv.horizontalHeader()
            header.setStretchLastSection(True)
            header.setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        except Exception:
            pass

        self._promoted_song_result_req_meta_model = m

        # Ctrl+V (TSV)
        self._promoted_song_result_req_meta_cp_filter = TSVCopyPasteFilter(
            tv,
            self._paste_into_promoted_song_result_req_meta_table,
        )
        tv.installEventFilter(self._promoted_song_result_req_meta_cp_filter)

        # DB draft load + auto-save
        self._promoted_song_result_req_meta_loading_guard = False
        self._load_promoted_song_result_req_meta_draft()
        m.itemChanged.connect(self._on_promoted_song_result_req_meta_item_changed)

        app = QApplication.instance()
        if app is not None:
            try:
                app.aboutToQuit.connect(self._save_promoted_song_result_req_meta_draft)
            except Exception:
                pass

    def _paste_into_promoted_song_result_req_meta_table(self) -> None:
        """promotedSongResultReqMetaList에 TSV를 붙여넣는다(1행 3열 고정)."""
        tv = getattr(self, "promotedSongResultReqMetaList", None)
        m = getattr(self, "_promoted_song_result_req_meta_model", None)
        if tv is None or m is None:
            return

        text = (QApplication.clipboard().text() or "").strip("\n\r")
        if not text.strip():
            return

        rows = [r for r in text.splitlines() if r is not None]
        data = [r.split("\t") for r in rows if r != ""]

        if not data:
            return

        # 헤더가 포함된 경우(제목/가수/홍보 기간) 첫 줄 제거
        if len(data[0]) >= 3:
            h0, h1, h2 = (data[0][0].strip(), data[0][1].strip(), data[0][2].strip())
            if h0 == "제목" and h1 == "가수" and ("홍보" in h2 or "기간" in h2):
                data = data[1:]

        if not data:
            return

        sel = tv.selectionModel().selectedIndexes() if tv.selectionModel() else []
        start_col = min((i.column() for i in sel), default=0)

        # 이 테이블은 1행만 사용하므로 첫 데이터 행만 반영
        row0 = data[0]
        for dc, val in enumerate(row0):
            c = start_col + dc
            if c >= 3:
                break
            it = QStandardItem(str(val).strip())
            it.setEditable(True)
            m.setItem(0, c, it)

        self._save_promoted_song_result_req_meta_draft()

    def _on_promoted_song_result_req_meta_item_changed(self, _item: QStandardItem) -> None:
        if getattr(self, "_promoted_song_result_req_meta_loading_guard", False):
            return
        self._save_promoted_song_result_req_meta_draft()

    def _load_promoted_song_result_req_meta_draft(self) -> None:
        """promoted_song_result_req_meta_draft의 마지막 값을 UI에 반영한다."""
        m = getattr(self, "_promoted_song_result_req_meta_model", None)
        if m is None:
            return

        try:
            q = QSqlQuery(self.db)
            q.prepare("""
                SELECT title, artist, promo_period_text
                FROM promoted_song_result_req_meta_draft
                WHERE id = 1
                LIMIT 1
            """)
            if not q.exec():
                return
            if not q.next():
                return

            title = q.value(0) or ""
            artist = q.value(1) or ""
            promo_period = q.value(2) or ""
        except Exception:
            return

        self._promoted_song_result_req_meta_loading_guard = True
        try:
            m.blockSignals(True)
            for c, val in enumerate([title, artist, promo_period]):
                it = m.item(0, c)
                if it is None:
                    it = QStandardItem("")
                    it.setEditable(True)
                    m.setItem(0, c, it)
                it.setText(str(val))
        finally:
            m.blockSignals(False)
            self._promoted_song_result_req_meta_loading_guard = False

    def _save_promoted_song_result_req_meta_draft(self) -> None:
        """promotedSongResultReqMetaList의 현재 값을 DB에 upsert한다."""
        m = getattr(self, "_promoted_song_result_req_meta_model", None)
        if m is None:
            return

        def _cell_text(col: int) -> str:
            it = m.item(0, col)
            return (it.text() if it is not None else "").strip()

        title = _cell_text(0)
        artist = _cell_text(1)
        promo_period = _cell_text(2)

        # TSV/줄바꿈/캐리지리턴 제거(붙여넣기 안정성)
        title = title.replace("\t", " ").replace("\n", " ").replace("\r", " ")
        artist = artist.replace("\t", " ").replace("\n", " ").replace("\r", " ")
        promo_period = promo_period.replace("\t", " ").replace("\n", " ").replace("\r", " ")

        try:
            q = QSqlQuery(self.db)
            q.prepare("""
                INSERT INTO promoted_song_result_req_meta_draft
                  (id, title, artist, promo_period_text, updated_at)
                VALUES
                  (1, :title, :artist, :promo_period_text, datetime('now','localtime'))
                ON CONFLICT(id) DO UPDATE SET
                  title = excluded.title,
                  artist = excluded.artist,
                  promo_period_text = excluded.promo_period_text,
                  updated_at = excluded.updated_at
            """)
            q.bindValue(":title", title)
            q.bindValue(":artist", artist)
            q.bindValue(":promo_period_text", promo_period)
            q.exec()
        except Exception:
            return

    # ---------------------------
    # 홍보곡 탭 - 홍보곡 결과 탭 (요청 리스트: 매장명/홍보 기간/시간대/횟수)
    # ---------------------------
    def _setup_promoted_song_result_req_table(self) -> None:
        """promotedSongResultReqList를 4열 입력 테이블로 구성하고, 마지막 입력을 임시 저장/복원(DB)한다."""
        # 이미 세팅되어 있으면 중복 초기화하지 않는다.
        if getattr(self, "_promoted_song_result_req_model", None) is not None and isinstance(getattr(self, "promotedSongResultReqList", None), QTableView):
            return

        placeholder = getattr(self, "promotedSongResultReqList", None)
        if placeholder is None:
            return

        # proto.py에서 promotedSongResultReqList가 QListView로 생성되어 있으므로, 동일 위치에 QTableView로 교체한다.
        parent_layout = getattr(self, "verticalLayout_12", None)
        insert_idx = -1
        if parent_layout is not None:
            insert_idx = parent_layout.indexOf(placeholder)

        tv = QTableView(placeholder.parentWidget())
        tv.setObjectName("promotedSongResultReqList")

        # 시트처럼 보이도록 기본 세팅
        tv.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        tv.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        tv.setEditTriggers(
            QAbstractItemView.EditTrigger.DoubleClicked
            | QAbstractItemView.EditTrigger.SelectedClicked
            | QAbstractItemView.EditTrigger.EditKeyPressed
        )
        tv.setWordWrap(False)
        tv.verticalHeader().setVisible(False)
        try:
            tv.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        except Exception:
            tv.horizontalHeader().setStretchLastSection(True)

        m = QStandardItemModel(0, 4, tv)
        m.setHorizontalHeaderLabels(["매장명", "홍보 기간", "시간대", "횟수"])
        tv.setModel(m)

        # 이벤트 필터: TSV 붙여넣기 / 선택영역 삭제(Backspace/Delete) / 선택영역 복사(Ctrl+C)
        self._promoted_song_result_req_tsv_filter = TSVCopyPasteFilter(
            tv,
            self._paste_into_promoted_song_result_req_table,
            copy_handler=lambda: self._copy_table_selection_to_clipboard(tv, m),
        )
        tv.installEventFilter(self._promoted_song_result_req_tsv_filter)
        self._promoted_song_result_req_delete_clear_filter = PutTableDeleteClearFilter(
            tv,
            self._clear_promoted_song_result_req_selection,
        )        
        tv.installEventFilter(self._promoted_song_result_req_delete_clear_filter)

        # placeholder 교체
        if parent_layout is not None:
            if insert_idx >= 0:
                parent_layout.insertWidget(insert_idx, tv)
            else:
                parent_layout.addWidget(tv)
            parent_layout.removeWidget(placeholder)

        placeholder.hide()
        placeholder.setParent(None)

        # 참조 갱신
        self.promotedSongResultReqList = tv
        self._promoted_song_result_req_model = m
        self._suspend_promoted_song_result_req_signals = False

        m.itemChanged.connect(self._on_promoted_song_result_req_model_changed)

        # DB 임시 저장값 복원 후, 항상 마지막에 빈 행 1개 유지
        self._load_promoted_song_result_req_draft()
        self._ensure_promoted_song_result_req_trailing_blank()

        # 앱 종료 시 마지막 상태 저장
        app = QApplication.instance()
        if app is not None:
            try:
                app.aboutToQuit.connect(self._save_promoted_song_result_req_draft)
            except Exception:
                pass


    def _promoted_song_result_req_insert_blank_row(self, row: int) -> None:
        """요청 리스트 모델에 빈 행을 추가한다."""
        m = self._promoted_song_result_req_model
        m.insertRow(row)
        for c in range(4):
            it = QStandardItem("")
            m.setItem(row, c, it)

    def _is_promoted_song_result_req_row_empty(self, row: int) -> bool:
        m = self._promoted_song_result_req_model
        for c in range(4):
            it = m.item(row, c)
            if it and (it.text() or "").strip():
                return False
        return True

    def _ensure_promoted_song_result_req_trailing_blank(self) -> None:
        """요청 리스트 끝에 항상 비어있는 행이 1개 있도록 보장한다."""
        m = getattr(self, "_promoted_song_result_req_model", None)
        if m is None:
            return

        if m.rowCount() == 0:
            self._promoted_song_result_req_insert_blank_row(0)
            return

        last = m.rowCount() - 1
        if not self._is_promoted_song_result_req_row_empty(last):
            self._promoted_song_result_req_insert_blank_row(m.rowCount())

    def _on_promoted_song_result_req_model_changed(self, _item: QStandardItem) -> None:
        if getattr(self, "_suspend_promoted_song_result_req_signals", False):
            return
        self._ensure_promoted_song_result_req_trailing_blank()
        self._save_promoted_song_result_req_draft()

    def _paste_into_promoted_song_result_req_table(self) -> None:
        """promotedSongResultReqList(요청 리스트)에 TSV 붙여넣기."""
        tsv = (QApplication.clipboard().text() or "").strip("\n\r")
        if not tsv.strip():
            return

        lines = [ln for ln in tsv.splitlines() if ln is not None]
        data = [ln.split("\t") for ln in lines]

        # 헤더 자동 스킵(매장명/홍보 기간/시간대/횟수)
        if data and len(data[0]) >= 2:
            h0 = (data[0][0] or "").strip()
            h1 = (data[0][1] or "").strip()
            if h0 in ("매장명", "매장 이름", "store", "Store") and h1 in ("홍보 기간", "홍보기간", "promo period", "Promotion period"):
                data = data[1:]

        tv = self.promotedSongResultReqList
        m = self._promoted_song_result_req_model

        sel = tv.selectionModel()
        if sel and sel.hasSelection():
            start = sel.selectedIndexes()[0]
            sr, sc = start.row(), start.column()
        else:
            sr, sc = 0, 0

        self._suspend_promoted_song_result_req_signals = True
        try:
            for r, row in enumerate(data):
                tr = sr + r
                while m.rowCount() <= tr:
                    self._promoted_song_result_req_insert_blank_row(m.rowCount())

                for c in range(4):
                    tc = sc + c
                    if tc >= 4:
                        continue
                    val = (row[c] if c < len(row) else "")
                    m.setData(m.index(tr, tc), (val or "").strip(), Qt.ItemDataRole.EditRole)
        finally:
            self._suspend_promoted_song_result_req_signals = False

        self._ensure_promoted_song_result_req_trailing_blank()
        self._save_promoted_song_result_req_draft()

    def _clear_promoted_song_result_req_selection(self) -> None:
        """선택된 셀(다중 선택 가능)을 비움."""
        tv = getattr(self, "promotedSongResultReqList", None)
        m = getattr(self, "_promoted_song_result_req_model", None)
        if tv is None or m is None:
            return

        sel = tv.selectionModel()
        if sel is None:
            return

        indexes = sel.selectedIndexes()
        if not indexes:
            return

        self._suspend_promoted_song_result_req_signals = True
        try:
            for idx in indexes:
                m.setData(idx, "", Qt.ItemDataRole.EditRole)
        finally:
            self._suspend_promoted_song_result_req_signals = False

        self._ensure_promoted_song_result_req_trailing_blank()
        self._save_promoted_song_result_req_draft()

    # ---------------------------
    # 홍보곡 탭 - 홍보곡 결과 탭 (요청 리스트 임시 저장)
    # ---------------------------
    def _load_promoted_song_result_req_draft(self) -> None:
        """DB에서 promotedSongResultReqList의 마지막 입력을 복원한다."""
        m = getattr(self, "_promoted_song_result_req_model", None)
        if m is None:
            return

        q = QSqlQuery(self.db)
        if not q.exec("SELECT tsv_text FROM promoted_song_result_req_list_draft WHERE id = 1;"):
            return
        if not q.next():
            return

        tsv = (q.value(0) or "").strip("\n\r")
        if not tsv.strip():
            return

        rows = []
        for line in tsv.splitlines():
            cols = line.split("\t")
            store_name = (cols[0] if len(cols) >= 1 else "").strip()
            promo_period = (cols[1] if len(cols) >= 2 else "").strip()
            time_block = (cols[2] if len(cols) >= 3 else "").strip()
            count_text = (cols[3] if len(cols) >= 4 else "").strip()
            if not (store_name or promo_period or time_block or count_text):
                continue
            rows.append((store_name, promo_period, time_block, count_text))

        if not rows:
            return

        self._suspend_promoted_song_result_req_signals = True
        try:
            m.removeRows(0, m.rowCount())
            for (store_name, promo_period, time_block, count_text) in rows:
                r = m.rowCount()
                self._promoted_song_result_req_insert_blank_row(r)
                m.setData(m.index(r, 0), store_name, Qt.ItemDataRole.EditRole)
                m.setData(m.index(r, 1), promo_period, Qt.ItemDataRole.EditRole)
                m.setData(m.index(r, 2), time_block, Qt.ItemDataRole.EditRole)
                m.setData(m.index(r, 3), count_text, Qt.ItemDataRole.EditRole)
        finally:
            self._suspend_promoted_song_result_req_signals = False

    def _save_promoted_song_result_req_draft(self) -> None:
        """현재 promotedSongResultReqList를 TSV로 직렬화해 DB에 저장한다."""
        m = getattr(self, "_promoted_song_result_req_model", None)
        if m is None:
            return

        lines = []
        for r in range(m.rowCount()):
            if self._is_promoted_song_result_req_row_empty(r):
                continue
            vals = []
            for c in range(4):
                it = m.item(r, c)
                vals.append(((it.text() if it else "") or "").strip())
            lines.append("\t".join(vals))

        tsv = "\n".join(lines)

        q = QSqlQuery(self.db)
        q.prepare(
            """
            INSERT INTO promoted_song_result_req_list_draft (id, tsv_text, updated_at)
            VALUES (1, :tsv, datetime('now','localtime'))
            ON CONFLICT(id) DO UPDATE SET
              tsv_text = excluded.tsv_text,
              updated_at = excluded.updated_at;
            """.strip()
        )
        q.bindValue(":tsv", tsv)
        q.exec()

    # ---------------------------
    # 홍보곡 탭 - 홍보곡 결과 탭 (결과 생성)
    # ---------------------------

    def _setup_promoted_song_result_output_list(self) -> None:
        """promotedSongResultList(결과 리스트) 출력 모델을 초기화한다."""
        view = getattr(self, "promotedSongResultList", None)
        if view is None:
            return

        # 현재 구현은 QListView 기반(한 줄=한 행, 탭으로 열 구분) 출력이다.
        if getattr(self, "_promoted_song_result_output_model", None) is None:
            m = QStandardItemModel(0, 1, view)
            view.setModel(m)
            try:
                view.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
            except Exception:
                pass
            self._promoted_song_result_output_model = m

    def _run_promoted_song_result_query(self) -> None:
        """promotedSongResultButton 클릭 시: 요청 리스트를 바탕으로 결과를 생성한다."""
        # 최신 입력을 우선 저장
        self._save_promoted_song_result_req_draft()

        self._setup_promoted_song_result_output_list()
        out_m = getattr(self, "_promoted_song_result_output_model", None)
        if out_m is None:
            return
        out_m.removeRows(0, out_m.rowCount())

        req_m = getattr(self, "_promoted_song_result_req_model", None)
        if req_m is None:
            return

        missing_stores: list[str] = []
        invalid_rows: list[str] = []

        no = 1
        for r in range(req_m.rowCount()):
            if self._is_promoted_song_result_req_row_empty(r):
                continue

            store_name = ((req_m.item(r, 0).text() if req_m.item(r, 0) else "") or "").strip()
            promo_period = ((req_m.item(r, 1).text() if req_m.item(r, 1) else "") or "").strip()
            time_label = ((req_m.item(r, 2).text() if req_m.item(r, 2) else "") or "").strip()
            count_text = ((req_m.item(r, 3).text() if req_m.item(r, 3) else "") or "").strip()

            if not store_name:
                continue

            # 홍보 기간 파싱 (db.parse_promo_period_text 사용)
            start_iso, end_iso = parse_promo_period_text(promo_period)
            if not start_iso or not end_iso:
                invalid_rows.append(f"{r+1}행: 홍보 기간 파싱 실패 ('{promo_period}')")
                continue

            try:
                start_d = date.fromisoformat(start_iso)
                end_d = date.fromisoformat(end_iso)
            except Exception:
                invalid_rows.append(f"{r+1}행: 홍보 기간 날짜 변환 실패 ('{promo_period}')")
                continue

            if end_d < start_d:
                invalid_rows.append(f"{r+1}행: 홍보 기간 범위가 역순입니다 ('{promo_period}')")
                continue

            # 시간대 파싱/정규화
            try:
                normalized_time, *_ = parse_time_label(time_label)
            except Exception:
                invalid_rows.append(f"{r+1}행: 시간대 파싱 실패 ('{time_label}')")
                continue

            # 횟수 파싱
            try:
                play_count = int(count_text)
            except Exception:
                invalid_rows.append(f"{r+1}행: 횟수는 정수여야 합니다 ('{count_text}')")
                continue
            if play_count <= 0:
                invalid_rows.append(f"{r+1}행: 횟수는 1 이상이어야 합니다 ('{count_text}')")
                continue

            # 매장 휴일 마스크 조회 (stores.name 기준)
            closed_mask = self._get_store_closed_weekdays_mask(store_name)
            if closed_mask is None:
                missing_stores.append(store_name)
                continue

            cur = start_d
            while cur <= end_d:
                if not self._is_store_closed_on_date(closed_mask, cur):
                    out_line = (
                        f"{no}\t{store_name}\t{cur.strftime('%Y.%m.%d')}\t{normalized_time}\t{play_count}"
                    )
                    out_m.appendRow(QStandardItem(out_line))
                    no += 1
                cur = cur + timedelta(days=1)

        # 예외/오류 표시
        if missing_stores or invalid_rows:
            parts: list[str] = []
            if missing_stores:
                uniq = sorted(set(missing_stores))
                parts.append("stores 테이블에 없는 매장을 스킵했습니다:\n- " + "\n- ".join(uniq))
            if invalid_rows:
                # 너무 길어지면 상위 20개만 표시
                tail = "" if len(invalid_rows) <= 20 else f"\n... (+{len(invalid_rows)-20}개)"
                parts.append("입력값 파싱 오류로 스킵한 행이 있습니다:\n- " + "\n- ".join(invalid_rows[:20]) + tail)

            try:
                QMessageBox.warning(self, "홍보곡 결과 생성 - 입력 오류", "\n\n".join(parts))
            except Exception:
                pass

    def _get_store_closed_weekdays_mask(self, store_name: str) -> int | None:
        """stores.name 기준으로 closed_weekdays_mask를 조회한다. 없으면 None."""
        q = QSqlQuery(self.db)
        q.prepare("SELECT closed_weekdays_mask FROM stores WHERE name = :name;")
        q.bindValue(":name", store_name)
        if not q.exec():
            return None
        if not q.next():
            return None
        try:
            return int(q.value(0) or 0)
        except Exception:
            return 0

    def _is_store_closed_on_date(self, closed_weekdays_mask: int, d: date) -> bool:
        """주어진 날짜가 휴무인지 여부. (일=1 ... 토=64)"""
        # date.weekday(): Mon=0 ... Sun=6
        w = d.weekday()
        bit = 1 << ((w + 1) % 7)  # Sun(6)->1, Mon(0)->2, ..., Sat(5)->64
        return (int(closed_weekdays_mask) & bit) != 0

    def _copy_promoted_song_result_all(self) -> None:
        """copyPromotedSongResultButton: 결과 전체를 TSV로 클립보드에 복사."""
        self._setup_promoted_song_result_output_list()
        m = getattr(self, "_promoted_song_result_output_model", None)
        if m is None:
            return

        lines: list[str] = []
        for r in range(m.rowCount()):
            it = m.item(r, 0)
            lines.append((it.text() if it else "") or "")
        QApplication.clipboard().setText("\n".join(lines))

        
    # ---------------------------
    # 유튜브 뮤직 연결 탭 (ytmusicapi)
    # ---------------------------
    def _setup_youtube_music_tab(self) -> None:
        """YoutubeMusicTab 초기 세팅: 상태/버튼/로그 및 요청 입력 테이블 세팅."""
        # 상태 초기화
        try:
            self.ytMusicApiStatus.setText("Status: Disconnected")
        except Exception:
            pass

        # 로그는 읽기 전용(append 용)
        try:
            self.ytMusicPlaylistLog.setReadOnly(True)
        except Exception:
            pass

        # 재연결 버튼
        if not getattr(self, "_ytmusic_connect_btn_hooked", False):
            try:
                self.ytMusicApiConnectButton.clicked.connect(self._on_click_ytmusic_connect)
                self._ytmusic_connect_btn_hooked = True
            except Exception:
                pass

        try:
            self.ytMusicApiConnectButton.setEnabled(True)
        except Exception:
            pass

        # 요청 입력 테이블 세팅
        self._setup_ytmusic_playlist_req_table()
        
        # 작업 수행 버튼 (삭제+복사)
        try:
            if not getattr(self, "_ytmusic_playlist_btn_hooked", False):
                self.ytMusicPlaylistButton.clicked.connect(self._on_click_ytmusic_playlist_run)
                self._ytmusic_playlist_btn_hooked = True
        except Exception:
            pass
        
        # browser.json 생성 버튼
        try:
            if not getattr(self, "_ytmusic_create_browser_json_btn_hooked", False):
                self.ytMusicCreateBrowserJsonButton.clicked.connect(self._on_click_ytmusic_create_browser_json)
                self._ytmusic_create_browser_json_btn_hooked = True
        except Exception:
            pass
        
        # 연결 객체
        if not hasattr(self, "_ytmusic_client"):
            self._ytmusic_client = None

    def _on_enter_youtube_music_tab(self) -> None:
        """탭 진입 시 browser.json 존재 여부 확인 후 연결 시도."""
        self._try_connect_ytmusic(force=False)

    def _on_click_ytmusic_connect(self) -> None:
        """재연결 버튼 클릭."""
        self._try_connect_ytmusic(force=True)

    def _append_ytmusic_log(self, msg: str) -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        line = f"[{ts}] {msg}"
        try:
            self.ytMusicPlaylistLog.appendPlainText(line)
        except Exception:
            pass

    def _find_browser_json_path(self) -> Path | None:
        """browser.json 후보 경로를 순서대로 탐색."""
        candidates: list[Path] = []
        try:
            # _app_db_path으로 browser.json 경로를 먼저 확인
            candidates.append(Path(_app_db_path("browser.json")))
        except Exception:
            pass
        try:
            candidates.append(Path.cwd() / "browser.json")
        except Exception:
            pass

        try:
            candidates.append(Path(sys.argv[0]).resolve().parent / "browser.json")
        except Exception:
            pass

        try:
            candidates.append(Path(__file__).resolve().parent / "browser.json")
        except Exception:
            pass

        for p in candidates:
            try:
                if p.is_file():
                    return p
            except Exception:
                continue
        return None

    def _set_ytmusic_ui_connected(self, connected: bool, reason: str | None = None) -> None:
        if connected:
            try:
                self.ytMusicApiStatus.setText("Status: Connected")
            except Exception:
                pass
            # 연결되더라도 재연결 가능하게 패치
            # try:
            #     self.ytMusicApiConnectButton.setEnabled(False)
            # except Exception:
            #     pass
        else:
            try:
                self.ytMusicApiStatus.setText("Status: Disconnected")
            except Exception:
                pass
            try:
                self.ytMusicApiConnectButton.setEnabled(True)
            except Exception:
                pass
            if reason:
                self._append_ytmusic_log(f"Connect failed: {reason}")

    def _try_connect_ytmusic(self, force: bool = False) -> bool:
        """browser.json 기반으로 ytmusicapi 연결을 시도한다."""
        if getattr(self, "_ytmusic_client", None) is not None and not force:
            self._set_ytmusic_ui_connected(True)
            return True

        browser_json = self._find_browser_json_path()
        if browser_json is None:
            self._set_ytmusic_ui_connected(False, reason="browser.json not found")
            return False

        try:
            from ytmusicapi import YTMusic  # type: ignore
        except Exception as e:
            self._ytmusic_client = None
            self._set_ytmusic_ui_connected(False, reason=f"ytmusicapi import error: {e}")
            return False

        try:
            # (FIX) exe(frozen) 환경에서 일부 의존 라이브러리가 gettext 번역 파일(domain='base')을
            # 찾지 못해 FileNotFoundError([Errno 2])를 발생시키는 케이스가 있어,
            # domain='base'에 대해서만 fallback=True로 강제한다.
            try:
                import gettext
                if not getattr(gettext, "__verby_base_domain_fallback_patched__", False):
                    _orig_translation = gettext.translation
                    def _verby_translation(domain, localedir=None, languages=None, class_=None, fallback=False):
                        if domain == "base":
                            fallback = True
                        return _orig_translation(
                            domain,
                            localedir=localedir,
                            languages=languages,
                            class_=class_,
                            fallback=fallback,
                        )
                    gettext.translation = _verby_translation  # type: ignore[assignment]
                    setattr(gettext, "__verby_base_domain_fallback_patched__", True)
            except Exception:
                pass

            ytm = YTMusic(str(browser_json))
            # 최소 검증 호출(실패해도 연결 파일 존재 자체는 확인됨)
            try:
                ytm.get_library_playlists(limit=1)
            except Exception:
                pass

            self._ytmusic_client = ytm
            self.statusbar.showMessage(f"YTMusic Connected using {browser_json}")
            self._append_ytmusic_log(f"Connected using {browser_json}")
            self._set_ytmusic_ui_connected(True)
            return True
        except Exception as e:
            self._ytmusic_client = None
            self.statusbar.showMessage(f"YTMusic Connecting Failed. 유튜브뮤직 연결 탭에서 문제를 해결하세요.")
            self._set_ytmusic_ui_connected(False, reason=str(e))
            return False


    # ---------------------------
    # 유튜브 뮤직 탭 - 요청 입력 테이블 (ytMusicPlaylistReqList)
    # ---------------------------
    def _setup_ytmusic_playlist_req_table(self) -> None:
        """ytMusicPlaylistReqList를 2열 테이블로 교체하고 TSV 붙여넣기/삭제를 활성화."""
        if getattr(self, "_ytmusic_playlist_req_table_ready", False):
            return
        self._ytmusic_playlist_req_table_ready = True

        old_view = self.ytMusicPlaylistReqList
        parent = old_view.parent() if hasattr(old_view, "parent") else None

        # proto.py에서 verticalLayout_11에 들어있음
        layout = getattr(self, "verticalLayout_11", None)
        insert_at = -1
        if layout is not None:
            try:
                insert_at = layout.indexOf(old_view)
            except Exception:
                insert_at = -1

        # QListView -> QTableView로 교체
        tv = QTableView(parent if isinstance(parent, QWidget) else None)
        tv.setObjectName("ytMusicPlaylistReqList")

        try:
            if layout is not None:
                layout.removeWidget(old_view)
            old_view.setParent(None)
        except Exception:
            pass

        m = QStandardItemModel(0, 2, tv)
        m.setHorizontalHeaderLabels(["대상(비우기)", "원본(추가)"])
        tv.setModel(m)

        tv.setEditTriggers(
            QAbstractItemView.EditTrigger.DoubleClicked
            | QAbstractItemView.EditTrigger.SelectedClicked
            | QAbstractItemView.EditTrigger.EditKeyPressed
        )
        tv.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        tv.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)

        try:
            tv.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        except Exception:
            pass

        self._ytmusic_playlist_req_model = m
        self._suspend_ytmusic_playlist_req_signals = False

        self._ytmusic_playlist_req_cp_filter = TSVCopyPasteFilter(
            tv,
            self._paste_into_ytmusic_playlist_req_table,
            lambda: self._copy_table_selection_to_clipboard(tv, m),
        )
        tv.installEventFilter(self._ytmusic_playlist_req_cp_filter)

        self._ytmusic_playlist_req_delete_filter = PutTableDeleteClearFilter(
            tv,
            self._clear_ytmusic_playlist_req_selection,
        )
        tv.installEventFilter(self._ytmusic_playlist_req_delete_filter)

        self._ytmusic_playlist_req_row_add_filter = PutTableRowAddFilter(
            tv,
            self._ensure_ytmusic_playlist_req_trailing_blank,
        )
        tv.installEventFilter(self._ytmusic_playlist_req_row_add_filter)

        m.itemChanged.connect(self._on_ytmusic_playlist_req_model_changed)
        self._load_ytmusic_playlist_req_draft()
        self._ensure_ytmusic_playlist_req_trailing_blank()

        # 레이아웃에 삽입
        if layout is not None:
            if insert_at >= 0:
                layout.insertWidget(insert_at, tv)
            else:
                layout.addWidget(tv)
        self.ytMusicPlaylistReqList = tv

    def _on_ytmusic_playlist_req_model_changed(self, _item: QStandardItem) -> None:
        if getattr(self, "_suspend_ytmusic_playlist_req_signals", False):
            return
        self._ensure_ytmusic_playlist_req_trailing_blank()
        self._save_ytmusic_playlist_req_draft()

    def _ytmusic_playlist_req_insert_blank_row(self, row: int) -> None:
        m = self._ytmusic_playlist_req_model
        m.insertRow(row)
        for c in range(m.columnCount()):
            m.setItem(row, c, QStandardItem(""))

    def _is_ytmusic_playlist_req_row_empty(self, row: int) -> bool:
        m = self._ytmusic_playlist_req_model
        if row < 0 or row >= m.rowCount():
            return True
        for c in range(m.columnCount()):
            it = m.item(row, c)
            if (it.text() if it else "").strip():
                return False
        return True

    def _ensure_ytmusic_playlist_req_trailing_blank(self) -> None:
        m = self._ytmusic_playlist_req_model
        if m.rowCount() == 0:
            self._suspend_ytmusic_playlist_req_signals = True
            try:
                self._ytmusic_playlist_req_insert_blank_row(0)
            finally:
                self._suspend_ytmusic_playlist_req_signals = False
            return

        if not self._is_ytmusic_playlist_req_row_empty(m.rowCount() - 1):
            self._suspend_ytmusic_playlist_req_signals = True
            try:
                self._ytmusic_playlist_req_insert_blank_row(m.rowCount())
            finally:
                self._suspend_ytmusic_playlist_req_signals = False

    def _paste_into_ytmusic_playlist_req_table(self) -> None:
        """ytMusicPlaylistReqList에 TSV 붙여넣기."""
        text = (QApplication.clipboard().text() or "").strip("\n\r")
        if not text.strip():
            return

        rows = [r for r in text.splitlines() if r is not None]
        data = [r.split("\t") for r in rows]

        # 헤더 자동 스킵(가능한 경우)
        if data and len(data[0]) >= 2:
            h0 = (data[0][0] or "").strip().lower()
            h1 = (data[0][1] or "").strip().lower()
            if (
                (h0 in ("대상", "target", "to_clear", "playlist_to_clear", "clear"))
                and (h1 in ("원본", "source", "from", "playlist_to_copy", "add"))
            ):
                data = data[1:]

        tv = self.ytMusicPlaylistReqList
        m = self._ytmusic_playlist_req_model

        sel = tv.selectionModel()
        if sel and sel.hasSelection():
            start = sel.selectedIndexes()[0]
            sr, sc = start.row(), start.column()
        else:
            sr, sc = 0, 0

        self._suspend_ytmusic_playlist_req_signals = True
        try:
            for r, row in enumerate(data):
                tr = sr + r
                while m.rowCount() <= tr:
                    self._ytmusic_playlist_req_insert_blank_row(m.rowCount())

                for c in range(2):
                    tc = sc + c
                    if tc >= 2:
                        continue
                    val = (row[c] if c < len(row) else "")
                    it = m.item(tr, tc)
                    if it is None:
                        it = QStandardItem("")
                        m.setItem(tr, tc, it)
                    it.setText((val or "").strip())
        finally:
            self._suspend_ytmusic_playlist_req_signals = False

        self._ensure_ytmusic_playlist_req_trailing_blank()
        self._save_ytmusic_playlist_req_draft()

    def _clear_ytmusic_playlist_req_selection(self) -> None:
        """Delete/Backspace로 선택된 셀을 엑셀처럼 일괄 비우기."""
        tv = getattr(self, "ytMusicPlaylistReqList", None)
        m = getattr(self, "_ytmusic_playlist_req_model", None)
        if tv is None or m is None:
            return

        sel = tv.selectionModel()
        if sel is None:
            return

        indexes = sel.selectedIndexes()
        if not indexes:
            return

        self._suspend_ytmusic_playlist_req_signals = True
        try:
            for idx in indexes:
                if not idx.isValid():
                    continue
                r, c = idx.row(), idx.column()
                if r < 0 or c < 0 or r >= m.rowCount() or c >= m.columnCount():
                    continue
                it = m.item(r, c)
                if it is None:
                    it = QStandardItem("")
                    m.setItem(r, c, it)
                else:
                    it.setText("")
        finally:
            self._suspend_ytmusic_playlist_req_signals = False

        self._ensure_ytmusic_playlist_req_trailing_blank()
        self._save_ytmusic_playlist_req_draft()
        
    # ---------------------------
    # 유튜브 뮤직 탭 - ytMusicPlaylistReqList DB 임시 저장
    # ---------------------------
    def _serialize_ytmusic_playlist_req_to_tsv(self) -> str:
        m = getattr(self, "_ytmusic_playlist_req_model", None)
        if m is None:
            return ""

        out: list[str] = []
        for r in range(m.rowCount()):
            it0 = m.item(r, 0)
            it1 = m.item(r, 1)
            a = (it0.text() if it0 is not None else "")
            b = (it1.text() if it1 is not None else "")
            a = (a or "").strip()
            b = (b or "").strip()
            if not a and not b:
                continue
            out.append(f"{a}\t{b}")
        return "\n".join(out)

    def _save_ytmusic_playlist_req_draft(self) -> None:
        # 로딩/일괄 편집 중에는 저장하지 않음
        if getattr(self, "_suspend_ytmusic_playlist_req_persist", False):
            return
        if getattr(self, "_suspend_ytmusic_playlist_req_signals", False):
            return

        db = getattr(self, "db", None)
        if db is None:
            return

        try:
            tsv = self._serialize_ytmusic_playlist_req_to_tsv()
            q = QSqlQuery(db)
            q.prepare(
                "INSERT OR REPLACE INTO ytmusic_playlist_req_draft(id, tsv_text, updated_at) "
                "VALUES (1, :tsv, datetime('now','localtime'));"
            )
            q.bindValue(":tsv", tsv)
            q.exec()
        except Exception:
            # 임시 저장 실패는 앱 동작을 막지 않도록 무시
            return

    def _load_ytmusic_playlist_req_draft(self) -> None:
        # 이미 로드한 경우 중복 로드 방지
        if getattr(self, "_ytmusic_playlist_req_draft_loaded", False):
            return

        db = getattr(self, "db", None)
        m = getattr(self, "_ytmusic_playlist_req_model", None)
        if db is None or m is None:
            return

        self._ytmusic_playlist_req_draft_loaded = True

        tsv = ""
        try:
            q = QSqlQuery(db)
            if q.exec("SELECT tsv_text FROM ytmusic_playlist_req_draft WHERE id = 1;") and q.next():
                tsv = q.value(0) or ""
        except Exception:
            tsv = ""

        self._suspend_ytmusic_playlist_req_persist = True
        self._suspend_ytmusic_playlist_req_signals = True
        try:
            try:
                m.blockSignals(True)
            except Exception:
                pass

            m.removeRows(0, m.rowCount())

            if tsv.strip():
                for line in tsv.splitlines():
                    if not line.strip():
                        continue
                    parts = line.split("\t")
                    a = (parts[0] if len(parts) > 0 else "").strip()
                    b = (parts[1] if len(parts) > 1 else "").strip()
                    row = m.rowCount()
                    m.insertRow(row)
                    m.setItem(row, 0, QStandardItem(a))
                    m.setItem(row, 1, QStandardItem(b))
        finally:
            try:
                m.blockSignals(False)
            except Exception:
                pass
            self._suspend_ytmusic_playlist_req_signals = False
            self._suspend_ytmusic_playlist_req_persist = False

        self._ensure_ytmusic_playlist_req_trailing_blank()    

    # ---------------------------
    # 유튜브 뮤직 탭 - 작업 실행 (삭제 + 복사)
    # ---------------------------
    def _read_ytmusic_playlist_req_mappings(self) -> list[tuple[str, str]]:
        """ytMusicPlaylistReqList 모델에서 (target_title, src_title) 목록을 읽는다.

        - src_title이 비어있으면 '삭제만' 수행한다.
        - target_title이 비어있는 행은 무시한다.
        """
        m = getattr(self, "_ytmusic_playlist_req_model", None)
        if m is None:
            return []

        out: list[tuple[str, str]] = []
        for r in range(m.rowCount()):
            it0 = m.item(r, 0)
            it1 = m.item(r, 1)
            target_title = ((it0.text() if it0 is not None else "") or "").strip()
            src_title = ((it1.text() if it1 is not None else "") or "").strip()
            if not target_title and not src_title:
                continue
            if not target_title:
                continue
            out.append((target_title, src_title))
        return out

    def _ytmusic_find_playlists_by_titles(self, yt, titles: list[str]) -> dict[str, list[dict]]:
        """라이브러리 플레이리스트 중 title이 정확히 일치하는 항목을 모은다."""
        library_playlists = yt.get_library_playlists(limit=None)

        by_title: dict[str, list[dict]] = {}
        for pl in (library_playlists or []):
            try:
                title = pl.get("title")
            except Exception:
                continue
            if not isinstance(title, str):
                continue
            by_title.setdefault(title, []).append(pl)

        result: dict[str, list[dict]] = {}
        for t in titles:
            result[t] = by_title.get(t, [])
        return result

    def _ytmusic_clear_playlist(self, yt, playlist_id: str, *, chunk_size: int = _YT_MUSIC_API_CHUNK_SIZE) -> int:
        """playlist_id 플레이리스트를 chunk_size 단위로 비운다. (삭제된 곡 수 반환)"""
        playlist = yt.get_playlist(playlist_id, limit=None)
        title = playlist.get("title", playlist_id)
        tracks = playlist.get("tracks", []) or []

        if not tracks:
            self._append_ytmusic_log(f"[INFO] 이미 비어 있음: '{title}' ({playlist_id})")
            return 0

        self._append_ytmusic_log(f"[INFO] '{title}' ({playlist_id}) 에서 {len(tracks)}곡 삭제 시작")
        for i in range(0, len(tracks), chunk_size):
            batch = tracks[i : i + chunk_size]
            yt.remove_playlist_items(playlist_id, batch)
            self._append_ytmusic_log(f"  - {i + 1} ~ {i + len(batch)}번째 곡 삭제 완료")
            try:
                QApplication.processEvents()
            except Exception:
                pass
        self._append_ytmusic_log(f"[DONE] '{title}' ({playlist_id}) 비우기 완료")
        return int(len(tracks))

    def _ytmusic_copy_tracks_to_playlist(
        self,
        yt,
        target_playlist_id: str,
        *,
        src_tracks: list[dict],
        src_title: str,
        chunk_size: int = _YT_MUSIC_API_CHUNK_SIZE,
        src_id: str,
    ) -> int:
        """src_tracks(소스 트랙들)를 target_playlist_id에 그대로 추가한다. (추가된 곡 수 반환)"""
        video_ids: list[str] = []
        for t in (src_tracks or []):
            try:
                v = t.get("videoId")
            except Exception:
                continue
            if isinstance(v, str):
                video_ids.append(v)

        if not video_ids:
            self._append_ytmusic_log(f"[INFO] 소스 '{src_title}' 에 videoId가 있는 트랙이 없습니다. 복사할 것이 없습니다.")
            return 0

        self._append_ytmusic_log(
            f"[INFO] 소스 '{src_title}' 에서 {len(video_ids)}곡을 타겟 플레이리스트에 추가 시작 ({target_playlist_id})"
        )

        for i in range(0, len(video_ids), chunk_size):
            batch = video_ids[i : i + chunk_size]
            yt.add_playlist_items(target_playlist_id, batch, duplicates=True)
            self._append_ytmusic_log(f"  - {i + 1} ~ {i + len(batch)}번째 곡 추가 완료")
            try:
                QApplication.processEvents()
            except Exception:
                pass

        self._append_ytmusic_log(f"[DONE] 소스 '{src_title}' 내용 복사 완료 → {target_playlist_id}")
        return int(len(video_ids))

    def _on_click_ytmusic_playlist_run(self) -> None:
        """ytMusicPlaylistButton: ytMusicPlaylistReqList 기반으로 '삭제 + (옵션)복사'를 실행."""
        # 0) 연결 확인(필요 시 연결 시도)
        if getattr(self, "_ytmusic_client", None) is None:
            self._try_connect_ytmusic(force=False)
        yt = getattr(self, "_ytmusic_client", None)
        if yt is None:
            try:
                QMessageBox.warning(self, "YTMusic", "ytmusicapi 연결이 필요합니다. browser.json을 확인한 뒤 재연결을 시도하세요.")
            except Exception:
                pass
            return

        # 1) 입력 읽기
        mappings = self._read_ytmusic_playlist_req_mappings()
        if not mappings:
            try:
                QMessageBox.information(self, "YTMusic", "ytMusicPlaylistReqList에 작업 대상이 없습니다.")
            except Exception:
                pass
            return

        # 2) 타이틀 목록 수집(공백 소스는 제외)
        all_titles_set: set[str] = set()
        for target_title, src_title in mappings:
            if target_title:
                all_titles_set.add(target_title)
            if src_title:
                all_titles_set.add(src_title)
        all_titles = list(all_titles_set)

        # 3) 라이브러리에서 이름으로 플레이리스트 찾기
        try:
            matches_by_title = self._ytmusic_find_playlists_by_titles(yt, all_titles)
        except Exception as e:
            try:
                QMessageBox.critical(self, "YTMusic", f"라이브러리 플레이리스트 조회 실패: {e}")
            except Exception:
                pass
            return

        # 캐시: playlistId -> get_playlist() 결과
        playlist_cache: dict[str, dict] = {}

        def get_playlist_cached(pid: str) -> dict:
            if pid not in playlist_cache:
                playlist_cache[pid] = yt.get_playlist(pid, limit=None)
            return playlist_cache[pid]

        # 각 타겟(중복 제목 포함) 단위로 엔트리 구성
        mapping_entries: list[dict] = []

        # ---------- PREVIEW 단계 ----------
        self._append_ytmusic_log("===== [YTMusic] 삭제 + (옵션)복사 PREVIEW =====")
        for target_title, src_title in mappings:
            target_pls = matches_by_title.get(target_title, [])

            self._append_ytmusic_log(f"")
            self._append_ytmusic_log(f"=== 매핑: 타겟='{target_title}'  ←  소스='{src_title}' ===")

            if not target_pls:
                self._append_ytmusic_log(f"[WARN] 제목이 '{target_title}' 인 타겟 플레이리스트를 찾지 못했습니다. 건너뜁니다.")
                continue

            src_pl = None
            src_tracks: list[dict] = []
            src_id = ""
            src_effective_title = src_title

            if src_title:
                src_pls = matches_by_title.get(src_title, [])
                if not src_pls:
                    self._append_ytmusic_log(f"[WARN] 제목이 '{src_title}' 인 소스 플레이리스트를 찾지 못했습니다. 건너뜁니다.")
                    continue

                if len(src_pls) > 1:
                    self._append_ytmusic_log(
                        f"[WARN] 제목이 '{src_title}' 인 소스 플레이리스트가 {len(src_pls)}개 있습니다. → 첫 번째만 사용합니다."
                    )

                src_pl = src_pls[0]
                src_id = str(src_pl.get("playlistId") or "")
                try:
                    src_detail = get_playlist_cached(src_id)
                    src_tracks = list(src_detail.get("tracks", []) or [])
                    src_effective_title = str(src_detail.get("title") or src_title)
                except Exception:
                    # 소스 상세 조회 실패 시에도 스킵(안전)
                    self._append_ytmusic_log(f"[WARN] 소스 '{src_title}' 상세 조회 실패. 건너뜁니다.")
                    continue

            if len(target_pls) > 1:
                self._append_ytmusic_log(
                    f"[WARN] 제목이 '{target_title}' 인 타겟 플레이리스트가 {len(target_pls)}개 있습니다. → 전부 대상으로 합니다."
                )

            for t_pl in target_pls:
                t_id = str(t_pl.get("playlistId") or "")
                try:
                    t_detail = get_playlist_cached(t_id)
                    t_effective_title = str(t_detail.get("title") or t_pl.get("title") or t_id)
                    t_tracks = list(t_detail.get("tracks", []) or [])
                    t_count = len(t_tracks)
                except Exception:
                    self._append_ytmusic_log(f"[WARN] 타겟 '{target_title}' 상세 조회 실패(playlistId={t_id}). 스킵합니다.")
                    continue

                # 안전장치: 타겟/소스 동일 id 방지
                if src_title and src_id and t_id == src_id:
                    self._append_ytmusic_log(
                        f"[ERROR] 타겟과 소스의 playlistId가 같습니다. (playlistId={t_id}) → 위험하므로 스킵합니다."
                    )
                    continue

                if src_title:
                    self._append_ytmusic_log(
                        f"[TARGET] '{t_effective_title}' ({t_id}) : {t_count}곡 삭제 후, "
                        f"소스 '{src_effective_title}'의 {len(src_tracks)}곡 복사"
                    )
                else:
                    self._append_ytmusic_log(
                        f"[TARGET] '{t_effective_title}' ({t_id}) : {t_count}곡 삭제 (소스 비어있음 → 삭제만)"
                    )

                mapping_entries.append(
                    {
                        "target_pl": t_pl,
                        "src_pl": src_pl,               # None이면 삭제만
                        "src_tracks": src_tracks,       # 삭제만이면 빈 리스트
                        "src_id": src_id,               # 삭제만이면 ""
                        "src_title": src_effective_title,
                    }
                )

        if not mapping_entries:
            self._append_ytmusic_log("[INFO] 작업할 대상 플레이리스트가 없습니다.")
            try:
                QMessageBox.information(self, "YTMusic", "작업할 대상 플레이리스트가 없습니다. 로그를 확인하세요.")
            except Exception:
                pass
            return

        # ---------- 확인 단계 ----------
        try:
            confirm = QMessageBox.question(
                self,
                "YTMusic",
                f"총 {len(mapping_entries)}개 대상 플레이리스트에 대해 '삭제 + (옵션)복사' 작업을 수행합니다.\n로그에 표시된 PREVIEW를 확인한 뒤 진행할까요?",
                QMessageBox.StandardButton.Ok | QMessageBox.StandardButton.Cancel,
            )
            if confirm != QMessageBox.StandardButton.Ok:
                self._append_ytmusic_log("[INFO] 사용자가 작업을 취소했습니다.")
                return
        except Exception:
            # 대화상자 실패 시에는 안전하게 중단
            return

        # 실행 중 버튼 비활성화
        btn = getattr(self, "ytMusicPlaylistButton", None)
        try:
            if btn is not None:
                btn.setEnabled(False)
        except Exception as e:
            pass
        
        chunk_size = _YT_MUSIC_API_CHUNK_SIZE
        try:
            self._append_ytmusic_log("===== [YTMusic] 실제 삭제 + (옵션)복사 시작 =====")
            for entry in mapping_entries:
                target_pl = entry.get("target_pl") or {}
                src_pl = entry.get("src_pl")
                src_tracks = entry.get("src_tracks") or []
                src_id = str(entry.get("src_id") or "")
                src_title = str(entry.get("src_title") or "")

                target_id = str(target_pl.get("playlistId") or "")
                target_title = str(target_pl.get("title") or target_id)

                if src_pl is not None:
                    # 방어 로직
                    if target_id and src_id and target_id == src_id:
                        self._append_ytmusic_log(
                            f"[ERROR] 타겟과 소스의 playlistId가 같습니다. (playlistId={target_id}) → 스킵합니다."
                        )
                        continue
                    self._append_ytmusic_log(
                        f"=== 타겟 '{target_title}' ({target_id})  ←  소스 '{src_title}' ({src_id}) ==="
                    )
                else:
                    self._append_ytmusic_log(f"=== 타겟 '{target_title}' ({target_id})  ←  소스 '' (삭제만) ===")

                # 1) 타겟 비우기
                self._ytmusic_clear_playlist(yt, target_id, chunk_size=chunk_size)

                # 2) 소스 내용 복사(옵션)
                if src_pl is not None and src_id:
                    self._ytmusic_copy_tracks_to_playlist(
                        yt,
                        target_playlist_id=target_id,
                        src_tracks=src_tracks,
                        src_title=src_title,
                        chunk_size=chunk_size,
                        src_id=src_id,
                    )

            self._append_ytmusic_log("[ALL DONE] 모든 매핑에 대해 삭제 + (옵션)복사를 완료했습니다.")
            try:
                QMessageBox.information(self, "YTMusic", "삭제/복사 작업이 완료되었습니다. 로그를 확인하세요.")
            except Exception:
                pass
        
        except Exception as e:
            self._append_ytmusic_log(f"[ERROR] 작업 중 예외 발생: {e}")
            # 후속 오류 방지: chunk_size를 200으로 낮춰 다음 실행 때 더 작은 배치로 처리
            try:
                self._append_ytmusic_log(
                        "[WARN] 작업 중 오류가 발생했습니다:\\n\\n{e}\n"
                )
                    
            except Exception:
                pass
            try:
                QMessageBox.critical(self, "YTMusic", f"작업 중 오류가 발생했습니다:\\n\\n{e}\n")
            except Exception:
                pass
        finally:
            try:
                if btn is not None:
                    btn.setEnabled(True)
            except Exception:
                pass

    def _on_click_ytmusic_create_browser_json(self) -> None:
        """ytMusicCreateBrowserJsonButton: headers_raw를 입력 받아 browser.json을 생성한다."""
        # 1) 입력 받기 (https://music.youtube.com/library/playlists 요청 헤더 raw)
        try:
            from PySide6.QtWidgets import QInputDialog
        except Exception as e:
            self._append_ytmusic_log(f"[ERROR] QInputDialog import 실패: {e}")
            try:
                QMessageBox.warning(self, "YTMusic", f"입력 창을 열 수 없습니다: {e}")
            except Exception:
                pass
            return

        headers_raw, ok = QInputDialog.getMultiLineText(
            self,
            "YTMusic - browser.json 생성",
            "https://music.youtube.com/library/playlists에서 복사한 browse?ctoken로 시작하는는 POST 요청 헤더(raw)를 붙여넣으세요.\n\n"
            "FireFox DevTools(F12 - 네트워크)에서 해당 요청을 우클릭 후 값 복사 - 요청 헤더 복사 후후 붙여넣으면 됩니다.",
            "",
        )
        if not ok:
            return

        headers_raw = (headers_raw or "").strip()
        if not headers_raw:
            try:
                QMessageBox.information(self, "YTMusic", "입력된 헤더가 비어 있습니다.")
            except Exception:
                pass
            return

        # 2) 저장 경로 = _app_db_path으로 결정
        try:
            out_path = Path(_app_db_path("browser.json"))
        except Exception:
            # 최후 폴백(예외 상황): 기존 로직 유지
            try:
                out_dir = Path(sys.argv[0]).resolve().parent
            except Exception:
                out_dir = Path.cwd()
            out_path = out_dir / "browser.json"

        # 3) 덮어쓰기 확인
        try:
            if out_path.exists():
                choice = QMessageBox.question(
                    self,
                    "YTMusic",
                    f"이미 browser.json이 존재합니다. 덮어쓸까요?\n\n{out_path}",
                    QMessageBox.StandardButton.Ok | QMessageBox.StandardButton.Cancel,
                )
                if choice != QMessageBox.StandardButton.Ok:
                    return
        except Exception:
            pass

        # 4) ytmusicapi.setup 호출
        try:
            from ytmusicapi import setup  # type: ignore
        except Exception as e:
            self._append_ytmusic_log(f"[ERROR] ytmusicapi import 실패: {e}")
            try:
                QMessageBox.warning(self, "YTMusic", f"ytmusicapi import 실패: {e}")
            except Exception:
                pass
            return

        try:
            # 요청하신 형태: ytmusicapi.setup(filepath="browser.json", headers_raw=... )
            setup(filepath=str(out_path), headers_raw=headers_raw)
            self._append_ytmusic_log(f"[DONE] browser.json 생성: {out_path}")
            try:
                QMessageBox.information(
                    self,
                    "YTMusic",
                    f"browser.json을 생성했습니다.\n\n{out_path}\n\n이제 '연결 시도'를 눌러 연결하세요.",
                )
            except Exception:
                pass
        except Exception as e:
            self._append_ytmusic_log(f"[ERROR] browser.json 생성 실패: {e}")
            try:
                QMessageBox.critical(self, "YTMusic", f"browser.json 생성 실패:\n\n{e}")
            except Exception:
                pass

    # ---------------------------
    # 최신곡 크롤링 탭 (GetNewSongTab)
    # ---------------------------
    def _setup_get_new_song_tab(self) -> None:
        """GetNewSongTab 초기 세팅: 버튼 연결."""
        # YTMusic 최신곡 추출 버튼
        try:
            if not getattr(self, "_get_new_ytmusic_song_btn_hooked", False):
                self.getNewYTMusicSongButton.clicked.connect(self._on_click_get_new_ytmusic_song)
                self._get_new_ytmusic_song_btn_hooked = True
        except Exception:
            pass

        try:
            self.getNewYTMusicSongButton.setEnabled(True)
        except Exception:
            pass
        
        # Melon 최신곡 추출 버튼
        try:
            if not getattr(self, "_get_new_melon_song_btn_hooked", False):
                self.getNewMelonSongButton.clicked.connect(self._on_click_get_new_melon_song)
                self._get_new_melon_song_btn_hooked = True
        except Exception:
            pass

        try:
            self.getNewMelonSongButton.setEnabled(True)
        except Exception:
            pass
        
        # Bugs 최신곡 추출 버튼
        try:
            if not getattr(self, "_get_new_bugs_song_btn_hooked", False):
                self.getNewBugsSongButton.clicked.connect(self._on_click_get_new_bugs_song)
                self._get_new_bugs_song_btn_hooked = True
        except Exception:
            pass

        try:
            self.getNewBugsSongButton.setEnabled(True)
        except Exception:
            pass


    def _append_get_new_song_log(self, msg: str) -> None:
        """최신곡 크롤링 탭 공용 로그(현재 UI에는 전용 로그 위젯이 없으므로 statusbar를 사용)."""
        ts = datetime.now().strftime("%H:%M:%S")
        line = f"[GetNewSongTab {ts}] {msg}"
        try:
            self.statusbar.showMessage(line)
        except Exception:
            pass

    def _on_click_get_new_ytmusic_song(self) -> None:
        """getNewYTMusicSongButton: ytmusic_new_to_xlsx.py 로직으로 최신곡 XLSX 생성."""
        # 출력 파일명 입력(확장자 자동 보정)
        default_name = "ytmusic_new_releases.xlsx"
        try:
            name, ok = QInputDialog.getText(
                self,
                "저장 파일명 입력",
                "저장할 엑셀 파일명을 입력하세요 (.xlsx):",
                text=default_name,
            )
        except Exception:
            return
        if not ok:
            return

        name = (name or "").strip()
        if not name:
            return

        out_path = Path(name)
        if out_path.suffix.lower() != ".xlsx":
            out_path = out_path.with_suffix(".xlsx")
        if not out_path.is_absolute():
            # 실행 디렉토리 기준으로 저장
            out_path = Path.cwd() / out_path

        try:
            self._append_get_new_song_log("YTMusic 최신곡 XLSX 생성 시작...")
            unique_total, released_added = self._export_ytmusic_new_releases_to_xlsx(out_path)
            self._append_get_new_song_log(
                f"완료: {out_path.name} | unique_tracks_total={unique_total} | released_added={released_added}"
            )
            QMessageBox.information(
                self,
                "완료",
                f"Saved: {out_path.name}\nunique_tracks_total={unique_total}\nreleased_added={released_added}",
            )
        except Exception as e:
            self._append_get_new_song_log(f"실패: {e}")
            QMessageBox.warning(self, "실패", f"YTMusic 최신곡 XLSX 생성 실패:\n{e}")

    def _export_ytmusic_new_releases_to_xlsx(self, out_xlsx: Path) -> tuple[int, int]:
        """ytmusic_new_to_xlsx.py의 로직을 앱 내부로 이식하여 XLSX를 생성한다.

        - 1) Explore의 new_releases(앨범/싱글)를 확장하여 트랙을 수집
        - 2) '릴리스드: 최신 국내외 음악' 플레이리스트 트랙을 추가 수집

        반환: (unique_tracks_total, released_added)
        """
        try:
            from ytmusicapi import YTMusic  # type: ignore
        except Exception as e:
            raise RuntimeError(f"ytmusicapi import 실패: {e}")

        browser_json = self._find_browser_json_path()
        if browser_json is None or not browser_json.exists():
            raise RuntimeError("browser.json을 찾지 못했습니다. 유튜브 뮤직 연결 탭에서 먼저 browser.json을 생성/배치하세요.")

        # 스크립트와 동일하게 한국 지역/언어로 고정 (Explore 응답/신곡 섹션 안정화 목적)
        ytm = YTMusic(str(browser_json), language="ko", location="KR")

        def artists_to_str(artists: object) -> str:
            if isinstance(artists, list):
                names: list[str] = []
                for a in artists:
                    if isinstance(a, dict) and a.get("name"):
                        names.append(str(a["name"]))
                return ", ".join(names)
            if isinstance(artists, dict) and artists.get("name"):
                return str(artists["name"])
            if isinstance(artists, str):
                return artists
            return ""

        def album_to_str(album_field: object) -> str:
            if isinstance(album_field, dict):
                return str(album_field.get("name") or album_field.get("title") or "")
            if isinstance(album_field, str):
                return album_field
            return ""

        def pick_playlist_candidate(results: object, target_title: str) -> dict | None:
            if not isinstance(results, list):
                return None
            # 1) 완전 일치 + resultType=playlist 우선
            for r in results:
                if not isinstance(r, dict):
                    continue
                if r.get("title") == target_title and r.get("resultType") == "playlist":
                    return r
            # 2) 포함 매칭(대소문자 무시)
            t = target_title.lower()
            for r in results:
                if not isinstance(r, dict):
                    continue
                title = str(r.get("title") or "")
                if title.lower().find(t) >= 0 and r.get("resultType") == "playlist":
                    return r
            # 3) 검색 결과 1개뿐이면 그걸 사용
            if len(results) == 1 and isinstance(results[0], dict):
                return results[0]
            return None

        # 스크립트 기본값(동일한 결과를 위해 최대한 유지)
        released_title = "릴리스드: 최신 국내외 음악"
        released_search_limit = 10
        released_max_tracks = 500
        max_albums = 50
        max_tracks_per_album = 50

        wb = Workbook()
        ws = wb.active
        if ws is None:
            raise RuntimeError("openpyxl Workbook.active가 None입니다.")
        ws.title = "ytmusic_new_releases"

        fetched_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        headers = [
            "fetched_at",
            "source",                # new_releases_album | released_playlist
            "source_title",          # 앨범/싱글 제목 or 플레이리스트 제목
            "source_type",           # Album/Single/Playlist 등
            "source_browseId",       # 앨범 browseId(MPREb_...) 또는 (옵션) browseId
            "source_playlistId",     # 플레이리스트Id 또는 (옵션) audioPlaylistId
            "source_artists",
            "trackNumber",
            "track_title",
            "track_artists",
            "track_album",
            "duration_text",
            "duration_seconds",
            "videoId",
            "url",
        ]
        ws.append(headers)

        seen_video_ids: set[str] = set()

        # -------------------------
        # 1) /new_releases: 앨범/싱글 블록
        # -------------------------
        explore = ytm.get_explore()
        new_releases = explore.get("new_releases") or []
        if (not isinstance(new_releases, list)) or (not new_releases):
            raise RuntimeError(
                "get_explore() 결과에서 new_releases를 찾지 못했습니다. "
                "계정/지역/시점에 따라 응답이 달라질 수 있습니다."
            )

        ws_dbg_alb = wb.create_sheet("new_releases_debug")
        ws_dbg_alb.append(["index", "title", "type", "artists", "browseId", "audioPlaylistId"])

        for i, rel in enumerate(new_releases[:max_albums]):
            if not isinstance(rel, dict):
                continue

            release_title = str(rel.get("title") or "")
            release_type = str(rel.get("type") or "")
            release_artists = artists_to_str(rel.get("artists"))
            browse_id = rel.get("browseId")
            audio_playlist_id = rel.get("audioPlaylistId")

            ws_dbg_alb.append([i, release_title, release_type, release_artists, browse_id, audio_playlist_id])

            tracks: list[dict] = []
            if isinstance(browse_id, str) and browse_id.startswith("MPREb_"):
                try:
                    album = ytm.get_album(browse_id)
                    tr_raw = album.get("tracks") or []
                    tracks = tr_raw if isinstance(tr_raw, list) else []
                except Exception:
                    tracks = []

            for tr in tracks[:max_tracks_per_album]:
                if not isinstance(tr, dict):
                    continue
                vid = tr.get("videoId")
                if not vid:
                    continue
                vid_s = str(vid)
                if vid_s in seen_video_ids:
                    continue
                seen_video_ids.add(vid_s)

                track_title = str(tr.get("title") or "")
                track_artists = artists_to_str(tr.get("artists"))
                track_album = album_to_str(tr.get("album")) or release_title
                duration_text = str(tr.get("duration") or "")
                duration_seconds = tr.get("duration_seconds")
                track_number = tr.get("trackNumber")

                url = f"https://music.youtube.com/watch?v={vid_s}"

                ws.append([
                    fetched_at,
                    "new_releases_album",
                    release_title,
                    release_type,
                    browse_id,
                    audio_playlist_id,
                    release_artists,
                    track_number,
                    track_title,
                    track_artists,
                    track_album,
                    duration_text,
                    duration_seconds,
                    vid_s,
                    url,
                ])

        # -------------------------
        # 2) /new_releases: "릴리스드: 최신 국내외 음악" 공식 플레이리스트
        # -------------------------
        search_results = ytm.search(
            query=released_title,
            filter="playlists",
            limit=released_search_limit,
            ignore_spelling=True,
        )
        if not isinstance(search_results, list):
            search_results = []

        candidate = pick_playlist_candidate(search_results, released_title)

        ws_dbg_pl = wb.create_sheet("released_playlist_search_debug")
        ws_dbg_pl.append(["idx", "title", "playlistId", "browseId", "author", "category", "resultType", "itemCount"])
        for idx, r in enumerate(search_results):
            if not isinstance(r, dict):
                continue
            ws_dbg_pl.append([
                idx,
                r.get("title"),
                r.get("playlistId"),
                r.get("browseId"),
                r.get("author"),
                r.get("category"),
                r.get("resultType"),
                r.get("itemCount"),
            ])

        if not candidate:
            raise RuntimeError(
                f"공식 플레이리스트 '{released_title}'를 검색 결과에서 특정하지 못했습니다.\n"
                "엑셀의 'released_playlist_search_debug' 시트에서 검색 결과를 확인해 주세요."
            )

        playlist_id = candidate.get("playlistId")
        browse_id = candidate.get("browseId")
        if (not playlist_id) and isinstance(browse_id, str) and browse_id.startswith("VL"):
            playlist_id = browse_id[2:]  # "VL" 제거 → 실제 playlistId
        if not playlist_id:
            raise RuntimeError("선택된 플레이리스트 결과에서 playlistId를 얻지 못했습니다.")

        pl = ytm.get_playlist(str(playlist_id), limit=released_max_tracks)
        pl_title = str(pl.get("title") or released_title)
        pl_tracks = pl.get("tracks") or []
        if not isinstance(pl_tracks, list):
            pl_tracks = []

        ws_dbg_plmeta = wb.create_sheet("released_playlist_meta")
        ws_dbg_plmeta.append(["playlistId", "title", "author", "trackCount", "duration", "year"])
        author_name = None
        author = pl.get("author")
        if isinstance(author, dict):
            author_name = author.get("name")
        ws_dbg_plmeta.append([
            pl.get("id"),
            pl.get("title"),
            author_name or author,
            pl.get("trackCount"),
            pl.get("duration"),
            pl.get("year"),
        ])

        released_added = 0
        for tr in pl_tracks:
            if released_added >= released_max_tracks:
                break
            if not isinstance(tr, dict):
                continue
            vid = tr.get("videoId")
            if not vid:
                continue
            vid_s = str(vid)
            if vid_s in seen_video_ids:
                continue
            seen_video_ids.add(vid_s)

            track_title = str(tr.get("title") or "")
            track_artists = artists_to_str(tr.get("artists"))
            track_album = album_to_str(tr.get("album"))
            duration_text = str(tr.get("duration")) if tr.get("duration") is not None else ""
            duration_seconds = tr.get("duration_seconds")
            track_number = tr.get("trackNumber")

            url = f"https://music.youtube.com/watch?v={vid_s}"

            ws.append([
                fetched_at,
                "released_playlist",
                pl_title,
                "Playlist",
                None,
                str(playlist_id),
                None,
                track_number,
                track_title,
                track_artists,
                track_album,
                duration_text,
                duration_seconds,
                vid_s,
                url,
            ])
            released_added += 1

        out_xlsx.parent.mkdir(parents=True, exist_ok=True)
        wb.save(str(out_xlsx))
        return (len(seen_video_ids), released_added)


    def _on_click_get_new_melon_song(self) -> None:
        """getNewMelonSongButton: melon_new_500_to_xlsx.py 로직으로 최신곡 XLSX 생성."""
        # 출력 파일명 입력(확장자 자동 보정)
        default_name = "melon_new_500.xlsx"
        try:
            name, ok = QInputDialog.getText(
                self,
                "저장 파일명 입력",
                "저장할 엑셀 파일명을 입력하세요 (.xlsx):",
                text=default_name,
            )
        except Exception:
            return
        if not ok:
            return

        name = (name or "").strip()
        if not name:
            return

        out_path = Path(name)
        if out_path.suffix.lower() != ".xlsx":
            out_path = out_path.with_suffix(".xlsx")
        if not out_path.is_absolute():
            # 실행 디렉토리 기준으로 저장
            out_path = Path.cwd() / out_path

        try:
            self._append_get_new_song_log("Melon 최신곡(500) XLSX 생성 시작...")
            rows = self._export_melon_new_500_to_xlsx(out_path)
            self._append_get_new_song_log(f"완료: {out_path.name} | rows={rows}")
            QMessageBox.information(self, "완료", f"Saved: {out_path.name}\nrows={rows}")
        except Exception as e:
            self._append_get_new_song_log(f"실패: {e}")
            QMessageBox.warning(self, "실패", f"Melon 최신곡 XLSX 생성 실패:\n{e}")

    def _export_melon_new_500_to_xlsx(self, out_xlsx: Path) -> int:
        """melon_new_500_to_xlsx.py의 로직을 앱 내부로 이식하여 XLSX를 생성한다.

        - 멜론 '최신 음악' listPaging 엔드포인트를 50곡*10페이지(총 500곡) 크롤링 (areaFlg=I)
        - song_id 기준 중복 제거 후 저장

        반환: rows(저장된 Track 수)
        """
        import re
        import time
        from dataclasses import dataclass
        from typing import List

        try:
            import requests  # type: ignore
        except Exception as e:
            raise RuntimeError(f"requests import 실패: {e}")

        try:
            from bs4 import BeautifulSoup  # type: ignore
        except Exception as e:
            raise RuntimeError(f"bs4 import 실패: {e}")

        from openpyxl import Workbook

        LIST_PAGING_URL = "https://www.melon.com/new/listPaging.htm"
        REFERER_URL = "https://www.melon.com/new/index.htm"

        @dataclass
        class Track:
            idx: int
            start_index: int
            song_id: str
            title: str
            artists: str
            album: str
            song_url: str
            album_url: str

        def _join_text(elems) -> str:
            out = []
            seen = set()
            for el in elems or []:
                t = el.get_text(strip=True)
                if t and t not in seen:
                    seen.add(t)
                    out.append(t)
            return ", ".join(out)

        def _extract_song_id(tr) -> str:
            # 1) data-song-no가 있으면 가장 안정적
            song_id = tr.get("data-song-no") or ""
            if song_id:
                return song_id

            # 2) href의 javascript:melon.link.goSongDetail('123') 형태 파싱
            html = str(tr)
            m = re.search(r"goSongDetail\(\s*[\"'](\d+)[\"']\s*\)", html)
            if m:
                return m.group(1)

            m = re.search(r"goSongDetail\\\('\s*(\d+)\s*'\\\)", html)
            if m:
                return m.group(1)

            return ""

        def _extract_album_id(tr) -> str:
            # album link에서 albumId 파싱
            for a in tr.select("a[href*='albumId=']"):
                href = a.get("href", "")
                m = re.search(r"albumId=(\d+)", href)
                if m:
                    return m.group(1)
            return ""

        def parse_list_paging_html(html: str) -> List[dict]:
            # melon_new_500_to_xlsx.py와 동일하되, lxml 미설치 환경 호환을 위해 parser fallback만 추가
            try:
                soup = BeautifulSoup(html, "lxml")
            except Exception:
                soup = BeautifulSoup(html, "html.parser")

            # 위키독스 예시 selector: '#frm > div > table > tbody > tr'
            # 다만 페이지 구조 변동 대비해 좀 넓게 잡음
            rows = soup.select("#frm table tbody tr")
            if not rows:
                rows = soup.select("table tbody tr")

            items = []
            for tr in rows:
                song_id = _extract_song_id(tr)
                if not song_id:
                    continue

                # title/artist/album: 멜론 표준 클래스 패턴 우선
                title_el = tr.select_one(".ellipsis.rank01 a") or tr.select_one(".rank01 a")
                artist_els = tr.select(".ellipsis.rank02 a") or tr.select(".rank02 a")
                album_el = tr.select_one(".ellipsis.rank03 a") or tr.select_one(".rank03 a")

                # fallback: td 인덱스 기반(위키독스 방식)
                tds = tr.find_all("td")
                if not title_el and len(tds) >= 5:
                    # td[4] 안에 곡명 a가 있는 경우가 많음
                    a = tds[4].find("a")
                    if a:
                        title_el = a
                if not artist_els and len(tds) >= 6:
                    # td[5] 안의 a들이 아티스트인 경우가 많음
                    artist_els = tds[5].select("a")
                if not album_el and len(tds) >= 7:
                    a = tds[6].find("a") or tds[7].find("a")
                    if a:
                        album_el = a

                title = title_el.get_text(strip=True) if title_el else ""
                artists = _join_text(artist_els)
                album = album_el.get_text(strip=True) if album_el else ""

                # URL 구성
                song_url = f"https://www.melon.com/song/detail.htm?songId={song_id}"

                album_id = _extract_album_id(tr)
                album_url = f"https://www.melon.com/album/detail.htm?albumId={album_id}" if album_id else ""

                if not title or not artists:
                    # 최소 정보가 없으면 스킵(차단/레이아웃 변화 시 노이즈 제거)
                    continue

                items.append(
                    {
                        "song_id": song_id,
                        "title": title,
                        "artists": artists,
                        "album": album,
                        "song_url": song_url,
                        "album_url": album_url,
                    }
                )

            return items

        def fetch_list_paging(session: requests.Session, area_flg: str, start_index: int, page_size: int) -> str:
            params = {"startIndex": str(start_index), "pageSize": str(page_size), "areaFlg": area_flg}
            headers = {
                "User-Agent": (
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/123.0.0.0 Safari/537.36"
                ),
                "Referer": REFERER_URL,
                "Accept-Language": "ko-KR,ko;q=0.9,en;q=0.8",
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
                # AJAX 호출처럼 보이게(사이트에 따라 유효)
                "X-Requested-With": "XMLHttpRequest",
            }

            r = session.get(LIST_PAGING_URL, params=params, headers=headers, timeout=30)
            if r.status_code != 200:
                raise RuntimeError(f"HTTP {r.status_code} {r.url}\nBODY(앞부분): {r.text[:400]}")
            r.encoding = r.apparent_encoding or "utf-8"
            return r.text

        def save_xlsx(rows: List[Track], out_path: str) -> None:
            wb = Workbook()
            ws = wb.active
            if ws is not None:
                ws.title = "melon_new_500"
            else:
                raise ValueError("Active worksheet is not initialized.")

            ws.append(["index", "startIndex", "song_id", "title", "artists", "album", "song_url", "album_url"])
            for r in rows:
                ws.append([r.idx, r.start_index, r.song_id, r.title, r.artists, r.album, r.song_url, r.album_url])

            wb.save(out_path)

        area = "I"  # I=국내, O=해외
        page_size = 50
        pages = 10
        sleep_sec = 0.8

        session = requests.Session()

        # 쿠키 세팅 목적(사이트에 따라 필요): 먼저 referer 페이지를 한번 방문
        try:
            session.get(
                REFERER_URL,
                headers={
                    "User-Agent": (
                        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                        "AppleWebKit/537.36 (KHTML, like Gecko) "
                        "Chrome/123.0.0.0 Safari/537.36"
                    ),
                    "Accept-Language": "ko-KR,ko;q=0.9,en;q=0.8",
                },
                timeout=30,
            )
        except Exception:
            pass

        collected: List[Track] = []
        seen = set()

        for p in range(pages):
            start_index = 1 + p * page_size
            html = fetch_list_paging(session, area, start_index, page_size)
            items = parse_list_paging_html(html)

            if not items:
                # 디버그 저장 (앱 호환: 저장 위치는 out_xlsx 폴더)
                dbg_path = out_xlsx.parent / f"debug_listPaging_startIndex_{start_index}.html"
                try:
                    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
                except Exception:
                    pass
                with open(dbg_path, "w", encoding="utf-8") as f:
                    f.write(html)
                raise RuntimeError(
                    f"파싱 결과가 비었습니다(startIndex={start_index}). "
                    f"{dbg_path.name} 파일을 열어 실제 HTML 구조/차단 여부를 확인하세요."
                )

            new_cnt = 0
            for it in items:
                key = it["song_id"]
                if key in seen:
                    continue
                seen.add(key)
                collected.append(
                    Track(
                        idx=len(collected) + 1,
                        start_index=start_index,
                        song_id=it["song_id"],
                        title=it["title"],
                        artists=it["artists"],
                        album=it["album"],
                        song_url=it["song_url"],
                        album_url=it["album_url"],
                    )
                )
                new_cnt += 1

            self._append_get_new_song_log(
                f"[OK] startIndex={start_index} parsed={len(items)} new={new_cnt} total={len(collected)}"
            )
            time.sleep(sleep_sec)

        out_xlsx.parent.mkdir(parents=True, exist_ok=True)
        save_xlsx(collected, str(out_xlsx))
        return len(collected)

    def _on_app_about_to_quit(self) -> None:
        """앱 종료 직전에 SQLite WAL을 checkpoint하여 -wal/-shm 파일을 정리한다.

        - WAL 모드에서는 -wal/-shm 파일이 생기는 것이 정상이다.
        - 종료 시 checkpoint 후 journal_mode=DELETE 전환을 시도하면(가능한 경우) 파일이 제거된다.
        - 강제 종료(프로세스 kill/크래시)에는 개입할 수 없다.
        """
        try:
            db = getattr(self, "db", None)
            if db is None:
                return
            checkpoint_and_close_db(db, remove_wal_files=True)
        except Exception:
            return
    
    def _on_click_get_new_bugs_song(self) -> None:
        """getNewBugsSongButton: bugs_new_totalpicked_500_to_xlsx.py 로직으로 최신곡 XLSX 생성.

        - 사용자에게 (1) 가져올 곡 수, (2) 저장할 파일명을 입력받는다.
        - 벅스 최신곡(totalpicked) 목록을 페이지 단위(50곡)로 크롤링하여 XLSX로 저장한다.
        """
        # 1) 가져올 곡 수 입력
        default_count = 500
        try:
            count, ok = QInputDialog.getInt(
                self,
                "가져올 곡 수 입력",
                "몇 곡까지 가져올까요? (예: 500)",
                value=default_count,
                minValue=1,
                maxValue=2000,
                step=50,
            )
        except Exception:
            return
        if not ok:
            return

        # 2) 출력 파일명 입력(확장자 자동 보정)
        default_name = f"bugs_new_totalpicked_{count}.xlsx"
        try:
            name, ok = QInputDialog.getText(
                self,
                "저장 파일명 입력",
                "저장할 엑셀 파일명을 입력하세요 (.xlsx):",
                text=default_name,
            )
        except Exception:
            return
        if not ok:
            return

        name = (name or "").strip()
        if not name:
            return

        out_path = Path(name)
        if out_path.suffix.lower() != ".xlsx":
            out_path = out_path.with_suffix(".xlsx")
        if not out_path.is_absolute():
            # 실행 디렉토리 기준으로 저장
            out_path = Path.cwd() / out_path

        try:
            self._append_get_new_song_log(f"Bugs 최신곡({count}) XLSX 생성 시작...")
            rows = self._export_bugs_new_totalpicked_to_xlsx(out_path, max_tracks=int(count))
            self._append_get_new_song_log(f"완료: {out_path.name} | rows={rows}")
            QMessageBox.information(self, "완료", f"Saved: {out_path.name}\nrows={rows}")
        except Exception as e:
            self._append_get_new_song_log(f"실패: {e}")
            QMessageBox.warning(self, "실패", f"Bugs 최신곡 XLSX 생성 실패:\n{e}")

    def _export_bugs_new_totalpicked_to_xlsx(self, out_xlsx: Path, max_tracks: int) -> int:
        """bugs_new_totalpicked_500_to_xlsx.py의 로직을 앱 내부로 이식하여 XLSX를 생성한다.

        - 벅스 '최신곡' (totalpicked) 페이지를 page=1..N 형태로 크롤링 (기본 50곡/페이지)
        - track_id 기준 중복 제거(없으면 title+artists) 후 max_tracks까지 저장
        - lxml 미설치 환경을 고려해 BeautifulSoup parser fallback(html.parser)을 포함

        반환: rows(저장된 TrackRow 수)
        """
        import math
        import re
        import time
        from dataclasses import dataclass
        from typing import List, Tuple

        if max_tracks <= 0:
            raise ValueError("max_tracks는 1 이상이어야 합니다.")

        try:
            import requests  # type: ignore
        except Exception as e:
            raise RuntimeError(f"requests import 실패: {e}")

        try:
            from bs4 import BeautifulSoup  # type: ignore
        except Exception as e:
            raise RuntimeError(f"bs4 import 실패: {e}")

        from openpyxl import Workbook

        BASE_URL = "https://music.bugs.co.kr/newest/track/totalpicked"
        per_page = 50
        sleep_sec = 0.8

        @dataclass
        class TrackRow:
            index: int
            page: int
            rank_in_page: int
            track_id: str
            title: str
            artists: str
            album: str
            track_url: str
            album_url: str

        def _dedup_join(items: List[str]) -> str:
            seen = set()
            out = []
            for x in items:
                x = (x or "").strip()
                if not x or x in seen:
                    continue
                seen.add(x)
                out.append(x)
            return ", ".join(out)

        def _abs_url(href: str) -> str:
            if not href:
                return ""
            if href.startswith("http://") or href.startswith("https://"):
                return href
            if href.startswith("//"):
                return "https:" + href
            if href.startswith("/"):
                return "https://music.bugs.co.kr" + href
            return "https://music.bugs.co.kr/" + href

        def _extract_track_id_from_any(text: str) -> str:
            """
            벅스는 보통 /track/{id} 형태 링크가 존재.
            혹은 onclick/스크립트 안에 숫자 ID가 포함될 수 있어 정규식으로 최대한 회수.
            """
            if not text:
                return ""
            m = re.search(r"/track/(\d+)", text)
            if m:
                return m.group(1)
            m = re.search(r"track\D+(\d{6,})", text)
            if m:
                return m.group(1)
            return ""

        def _extract_album_id_from_any(text: str) -> str:
            if not text:
                return ""
            m = re.search(r"/album/(\d+)", text)
            return m.group(1) if m else ""

        def fetch_page(session: requests.Session, page: int) -> str:
            headers = {
                "User-Agent": (
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/123.0.0.0 Safari/537.36"
                ),
                "Referer": BASE_URL,
                "Accept-Language": "ko-KR,ko;q=0.9,en;q=0.8",
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
            }
            r = session.get(BASE_URL, params={"page": str(page)}, headers=headers, timeout=30)
            if r.status_code != 200:
                raise RuntimeError(f"HTTP {r.status_code} from {r.url}\nBODY(앞부분): {r.text[:400]}")
            r.encoding = r.apparent_encoding or "utf-8"
            return r.text

        def parse_tracks(html: str) -> List[Tuple[str, str, str, str, str]]:
            """
            반환: (track_id, title, artists, album, album_url)
            - DOM이 바뀔 수 있어 selector를 여러 단계로 시도
            """
            try:
                soup = BeautifulSoup(html, "lxml")
            except Exception:
                soup = BeautifulSoup(html, "html.parser")

            # 1) 가장 흔한 패턴: table 기반
            rows = soup.select("table.trackList tbody tr")
            if not rows:
                rows = soup.select("table.list tbody tr")
            if not rows:
                rows = soup.select("tbody tr")

            parsed: List[Tuple[str, str, str, str, str]] = []

            for tr in rows:
                # 너무 많은 비-곡 tr이 섞일 수 있으므로, 제목/아티스트가 잡히는 row만 채택
                title_el = (
                    tr.select_one("p.title a")
                    or tr.select_one("p.title")
                    or tr.select_one(".title a")
                    or tr.select_one(".title")
                )
                artist_els = tr.select("p.artist a") or tr.select(".artist a")
                album_el = tr.select_one("a.album") or tr.select_one("p.album a") or tr.select_one(".album a")

                title = title_el.get_text(strip=True) if title_el else ""
                artists = _dedup_join([a.get_text(strip=True) for a in artist_els]) if artist_els else ""
                album = album_el.get_text(strip=True) if album_el else ""

                # track_id: row attr / checkbox value / track link / regex fallback
                track_id = ""
                for attr in ("trackid", "trackId", "data-track-id", "data-trackid"):
                    track_id = tr.get(attr) or ""
                    if track_id:
                        break

                if not track_id:
                    cb = tr.select_one("input[type=checkbox][value]")
                    if cb and cb.get("value"):
                        # value가 숫자 ID인 경우가 흔함
                        v = str(cb.get("value")).strip()
                        if v.isdigit():
                            track_id = v

                if not track_id:
                    # /track/{id} 링크 탐색
                    a_track = tr.select_one("a[href*='/track/']")
                    if a_track and a_track.get("href"):
                        track_id = _extract_track_id_from_any(str(a_track.get("href")))

                if not track_id:
                    # 최후: row html 전체에서 regex
                    track_id = _extract_track_id_from_any(str(tr))

                # album_url (가능하면)
                album_url = ""
                if album_el and album_el.get("href"):
                    href = album_el.get("href")
                    if href and "/album/" in href:
                        album_url = _abs_url(href if isinstance(href, str) else "")
                    else:
                        # albumId가 스크립트로 들어가는 경우 대비
                        aid = _extract_album_id_from_any(str(href) if href else "")
                        if aid:
                            album_url = f"https://music.bugs.co.kr/album/{aid}"
                if not album_url:
                    # row 전체에서 album/ID 찾기
                    aid = _extract_album_id_from_any(str(tr))
                    if aid:
                        album_url = f"https://music.bugs.co.kr/album/{aid}"

                # 일부 페이지에서는 title/artist가 table 밖 텍스트로만 노출되는 경우가 있어
                # 이 selector가 실패할 수 있음. 그 경우를 대비해 최소 필터만 둠.
                if not title or not artists:
                    continue

                parsed.append((str(track_id), title, artists, album, album_url))

            # 2) table selector가 구조를 못 잡는 경우를 대비한 fallback:
            #    본문에서 /track/{id} 링크를 모아 주변 텍스트로 추정(정확도 낮아서 기본은 미사용)
            #    -> 파싱 결과가 0이면 디버그 HTML로 확인 후 selector 조정이 더 안전
            return parsed

        def save_xlsx(rows: List[TrackRow], out_path: str) -> None:
            wb = Workbook()
            ws = wb.active
            if ws is not None:
                ws.title = "bugs_new_totalpicked"
            else:
                raise ValueError("Worksheet is not initialized properly.")

            ws.append([
                "index", "page", "rank_in_page",
                "track_id", "title", "artists", "album",
                "track_url", "album_url"
            ])

            for r in rows:
                ws.append([
                    r.index, r.page, r.rank_in_page,
                    r.track_id, r.title, r.artists, r.album,
                    r.track_url, r.album_url
                ])

            wb.save(out_path)

        session = requests.Session()

        all_rows: List[TrackRow] = []
        seen_keys = set()

        pages = int(math.ceil(max_tracks / per_page))

        for page in range(1, pages + 1):
            html = fetch_page(session, page)
            items = parse_tracks(html)

            if not items:
                dbg_path = out_xlsx.parent / f"debug_bugs_totalpicked_page_{page}.html"
                try:
                    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
                except Exception:
                    pass
                with open(dbg_path, "w", encoding="utf-8") as f:
                    f.write(html)
                raise RuntimeError(
                    f"파싱 결과가 비었습니다(page={page}). {dbg_path.name} 파일을 열어 HTML 구조를 확인하세요."
                )

            # 페이지당 상위 50개로 자르기(페이지가 더 길게 내려오는 경우 대비)
            items = items[:per_page]

            new_cnt = 0
            for i, (track_id, title, artists, album, album_url) in enumerate(items, start=1):
                # dedup: track_id 우선, 없으면 title+artists로
                key = track_id if track_id else f"{title}::{artists}"
                if key in seen_keys:
                    continue
                seen_keys.add(key)

                all_rows.append(TrackRow(
                    index=len(all_rows) + 1,
                    page=page,
                    rank_in_page=i,
                    track_id=track_id,
                    title=title,
                    artists=artists,
                    album=album,
                    track_url=(f"https://music.bugs.co.kr/track/{track_id}" if track_id else ""),
                    album_url=album_url,
                ))
                new_cnt += 1

                if len(all_rows) >= max_tracks:
                    break

            self._append_get_new_song_log(
                f"[OK] page={page} parsed={len(items)} new={new_cnt} total={len(all_rows)}"
            )

            if len(all_rows) >= max_tracks:
                break

            time.sleep(sleep_sec)

        out_xlsx.parent.mkdir(parents=True, exist_ok=True)
        save_xlsx(all_rows[:max_tracks], str(out_xlsx))
        return len(all_rows[:max_tracks])


def main():
    app = QApplication(sys.argv)
    w = MainWindow()
    app.aboutToQuit.connect(w._on_app_about_to_quit)
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()