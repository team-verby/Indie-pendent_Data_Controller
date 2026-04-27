import argparse
import datetime as dt
from typing import Any, Dict, List, Optional, Tuple

from openpyxl import Workbook
from ytmusicapi import YTMusic


DEFAULT_RELEASED_TITLE = "릴리스드: 최신 국내외 음악"


def artists_to_str(artists: Any) -> str:
    if isinstance(artists, list):
        names = []
        for a in artists:
            if isinstance(a, dict) and a.get("name"):
                names.append(a["name"])
        return ", ".join(names)
    if isinstance(artists, dict) and artists.get("name"):
        return str(artists["name"])
    if isinstance(artists, str):
        return artists
    return ""


def album_to_str(album_field: Any) -> str:
    # ytmusicapi 버전/엔드포인트에 따라 album이 str이거나 dict일 수 있음
    if isinstance(album_field, dict):
        return album_field.get("name") or album_field.get("title") or ""
    if isinstance(album_field, str):
        return album_field
    return ""


def pick_playlist_candidate(
    results: List[Dict[str, Any]],
    target_title: str
) -> Optional[Dict[str, Any]]:
    # 1) 완전 일치 우선
    for r in results:
        if (r.get("resultType") == "playlist") and (r.get("title") == target_title):
            return r

    # 2) 공백/대소문자 무시 일치
    tt = "".join(target_title.lower().split())
    for r in results:
        if r.get("resultType") != "playlist":
            continue
        title = r.get("title") or ""
        if "".join(title.lower().split()) == tt:
            return r

    # 3) 포함 매칭(최후)
    for r in results:
        if r.get("resultType") != "playlist":
            continue
        title = r.get("title") or ""
        if target_title in title:
            return r

    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--auth", default="browser.json", help="browser.json 경로")
    ap.add_argument("--out", default="ytmusic_new_releases.xlsx", help="저장할 xlsx 파일명")

    # /new_releases의 앨범/싱글 블록(Explore new_releases)
    ap.add_argument("--max-albums", type=int, default=50, help="new_releases에서 처리할 앨범/싱글 수")
    ap.add_argument("--max-tracks-per-album", type=int, default=50, help="앨범당 최대 트랙 수")

    # /new_releases에 노출되는 '릴리스드' 공식 플레이리스트
    ap.add_argument("--released-title", default=DEFAULT_RELEASED_TITLE, help="공식 플레이리스트 제목(정확 매칭 우선)")
    ap.add_argument("--released-search-limit", type=int, default=10, help="플레이리스트 검색 결과 수")
    ap.add_argument("--released-max-tracks", type=int, default=500, help="릴리스드 플레이리스트에서 최대 트랙 수")

    ap.add_argument("--language", default="ko", help="ytmusicapi language (기본 ko)")
    ap.add_argument("--location", default="KR", help="ytmusicapi location (기본 KR)")
    args = ap.parse_args()

    ytm = YTMusic(args.auth, language=args.language, location=args.location)
    fetched_at = dt.datetime.now().isoformat(timespec="seconds")

    wb = Workbook()
    ws = wb.active
    if ws is None:
        raise RuntimeError("Failed to initialize the active worksheet.")
    ws.title = "new_releases_tracks"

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

    seen_video_ids = set()

    # -------------------------
    # 1) /new_releases: 앨범/싱글 블록 (ExploreMixin.get_explore().new_releases)
    # -------------------------
    explore = ytm.get_explore()
    new_releases = explore.get("new_releases") or []
    if not isinstance(new_releases, list) or not new_releases:
        raise RuntimeError(
            "get_explore() 결과에서 new_releases를 찾지 못했습니다. "
            "계정/지역/시점에 따라 응답이 달라질 수 있습니다."
        )

    # 디버그 시트(앨범/싱글 목록)
    ws_dbg_alb = wb.create_sheet("new_releases_debug")
    ws_dbg_alb.append(["index", "title", "type", "artists", "browseId", "audioPlaylistId"])

    for i, rel in enumerate(new_releases[: args.max_albums]):
        if not isinstance(rel, dict):
            continue

        release_title = rel.get("title", "")
        release_type = rel.get("type", "")
        release_artists = artists_to_str(rel.get("artists"))
        browse_id = rel.get("browseId")
        audio_playlist_id = rel.get("audioPlaylistId")

        ws_dbg_alb.append([i, release_title, release_type, release_artists, browse_id, audio_playlist_id])

        # 보통 browseId=MPREb_... 이므로 get_album()으로 트랙 펼치기
        tracks: List[Dict[str, Any]] = []
        if isinstance(browse_id, str) and browse_id.startswith("MPREb_"):
            try:
                album = ytm.get_album(browse_id)
                tracks = album.get("tracks") or []
            except Exception:
                tracks = []
        else:
            tracks = []

        for tr in tracks[: args.max_tracks_per_album]:
            if not isinstance(tr, dict):
                continue
            vid = tr.get("videoId")
            if not vid:
                continue
            if vid in seen_video_ids:
                continue
            seen_video_ids.add(vid)

            track_title = tr.get("title", "")
            track_artists = artists_to_str(tr.get("artists"))
            track_album = album_to_str(tr.get("album")) or release_title
            duration_text = tr.get("duration", "")
            duration_seconds = tr.get("duration_seconds")
            track_number = tr.get("trackNumber")

            url = f"https://music.youtube.com/watch?v={vid}"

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
                vid,
                url,
            ])

    # -------------------------
    # 2) /new_releases: "릴리스드: 최신 국내외 음악" 공식 플레이리스트 트랙도 아래로 추가
    #    - 페이지에서 playlistId를 직접 얻기 어렵기 때문에, 정확한 제목으로 플레이리스트 검색 후 get_playlist
    # -------------------------
    released_title = args.released_title

    search_results = ytm.search(
        query=released_title,
        filter="playlists",
        limit=args.released_search_limit,
        ignore_spelling=True,
    )

    candidate = pick_playlist_candidate(search_results, released_title)

    # 디버그 시트(검색 결과 확인용)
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
            f"엑셀의 'released_playlist_search_debug' 시트에서 검색 결과를 확인한 뒤,\n"
            f"--released-title 값을 실제 표시 제목으로 맞추거나, 코드의 매칭 조건을 조정하세요."
        )

    playlist_id = candidate.get("playlistId")
    browse_id = candidate.get("browseId")

    # ytmusicapi search 결과에서 playlist는 browseId = "VL" + playlistId 형태인 경우가 흔함
    if not playlist_id and isinstance(browse_id, str) and browse_id.startswith("VL"):
        playlist_id = browse_id[2:]  # "VL" 제거 → 실제 playlistId
 
    if not playlist_id:
        raise RuntimeError(
            "선택된 플레이리스트 결과에서 playlistId를 얻지 못했습니다. "
            "candidate에 browseId/playlistId가 어떻게 들어오는지 "
            "'released_playlist_search_debug' 시트를 확인하세요."
        )

    pl = ytm.get_playlist(playlist_id, limit=min(args.released_max_tracks, 5000))
    pl_title = pl.get("title") or released_title
    pl_tracks = pl.get("tracks") or []

    # 플레이리스트 메타 디버그
    ws_dbg_plmeta = wb.create_sheet("released_playlist_meta")
    ws_dbg_plmeta.append(["playlistId", "title", "author", "trackCount", "duration", "year"])
    ws_dbg_plmeta.append([
        pl.get("id"),
        pl.get("title"),
        (pl.get("author") or {}).get("name") if isinstance(pl.get("author"), dict) else pl.get("author"),
        pl.get("trackCount"),
        pl.get("duration"),
        pl.get("year"),
    ])

    count_added = 0
    for tr in pl_tracks:
        if count_added >= args.released_max_tracks:
            break
        if not isinstance(tr, dict):
            continue

        vid = tr.get("videoId")
        if not vid:
            continue
        if vid in seen_video_ids:
            continue
        seen_video_ids.add(vid)

        track_title = tr.get("title", "")
        track_artists = artists_to_str(tr.get("artists"))
        track_album = album_to_str(tr.get("album"))
        duration_text = tr.get("duration", "")
        duration_seconds = tr.get("duration_seconds")
        track_number = tr.get("trackNumber")

        url = f"https://music.youtube.com/watch?v={vid}"

        ws.append([
            fetched_at,
            "released_playlist",
            pl_title,
            "Playlist",
            None,
            playlist_id,
            None,

            track_number,
            track_title,
            track_artists,
            track_album,
            duration_text,
            duration_seconds,
            vid,
            url,
        ])
        count_added += 1

    wb.save(args.out)
    print(f"Saved: {args.out} | unique_tracks_total={len(seen_video_ids)} | released_added={count_added}")


if __name__ == "__main__":
    main()
