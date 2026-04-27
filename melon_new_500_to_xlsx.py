import argparse
import re
import time
from dataclasses import dataclass
from typing import List, Optional

import requests
from bs4 import BeautifulSoup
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
    soup = BeautifulSoup(html, "lxml")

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

    ws.append(
        ["index", "startIndex", "song_id", "title", "artists", "album", "song_url", "album_url"]
    )
    for r in rows:
        ws.append(
            [
                r.idx,
                r.start_index,
                r.song_id,
                r.title,
                r.artists,
                r.album,
                r.song_url,
                r.album_url,
            ]
        )

    wb.save(out_path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--area", default="I", choices=["I", "O"], help="I=국내, O=해외")
    ap.add_argument("--out", default="melon_new_500.xlsx", help="저장할 xlsx 파일명")
    ap.add_argument("--page-size", type=int, default=50, help="페이지당 곡 수(기본 50)")
    ap.add_argument("--pages", type=int, default=10, help="페이지 수(기본 10 => 500곡)")
    ap.add_argument("--sleep", type=float, default=0.8, help="요청 간 sleep(초)")
    args = ap.parse_args()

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

    for p in range(args.pages):
        start_index = 1 + p * args.page_size
        html = fetch_list_paging(session, args.area, start_index, args.page_size)
        items = parse_list_paging_html(html)

        if not items:
            # 디버그 저장
            dbg = f"debug_listPaging_startIndex_{start_index}.html"
            with open(dbg, "w", encoding="utf-8") as f:
                f.write(html)
            raise RuntimeError(
                f"파싱 결과가 비었습니다(startIndex={start_index}). "
                f"{dbg} 파일을 열어 실제 HTML 구조/차단 여부를 확인하세요."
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

        print(f"[OK] startIndex={start_index} parsed={len(items)} new={new_cnt} total={len(collected)}")
        time.sleep(args.sleep)

    save_xlsx(collected, args.out)
    print(f"Saved: {args.out} (rows={len(collected)})")


if __name__ == "__main__":
    main()
