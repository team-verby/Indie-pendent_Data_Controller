import argparse
import re
import time
from dataclasses import dataclass
from typing import List, Optional, Tuple

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook


BASE_URL = "https://music.bugs.co.kr/newest/track/totalpicked"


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
    soup = BeautifulSoup(html, "lxml")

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

        track_url = f"https://music.bugs.co.kr/track/{track_id}" if track_id else ""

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


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pages", type=int, default=10, help="가져올 페이지 수(기본 10 => 500곡)")
    ap.add_argument("--per-page", type=int, default=50, help="페이지당 곡 수(기본 50)")
    ap.add_argument("--sleep", type=float, default=0.8, help="요청 간 sleep(초)")
    ap.add_argument("--out", default="bugs_new_totalpicked_500.xlsx", help="저장할 xlsx 파일명")
    args = ap.parse_args()

    session = requests.Session()

    all_rows: List[TrackRow] = []
    seen_keys = set()

    for page in range(1, args.pages + 1):
        html = fetch_page(session, page)
        items = parse_tracks(html)

        if not items:
            dbg = f"debug_bugs_totalpicked_page_{page}.html"
            with open(dbg, "w", encoding="utf-8") as f:
                f.write(html)
            raise RuntimeError(
                f"파싱 결과가 비었습니다(page={page}). {dbg} 파일을 열어 HTML 구조를 확인하세요."
            )

        # 페이지당 상위 50개로 자르기(페이지가 더 길게 내려오는 경우 대비)
        items = items[:args.per_page]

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

        print(f"[OK] page={page} parsed={len(items)} new={new_cnt} total={len(all_rows)}")
        time.sleep(args.sleep)

    save_xlsx(all_rows, args.out)
    print(f"Saved: {args.out} (rows={len(all_rows)})")


if __name__ == "__main__":
    main()
