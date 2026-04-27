# -*- coding: utf-8 -*-
from __future__ import annotations

import sys
from pathlib import Path
import fitz  # PyMuPDF
from reportlab.pdfgen import canvas
from reportlab.lib.colors import HexColor
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont


# -----------------------------
# PyInstaller(onefile/onedir)에서도 동작하는 리소스 경로
# -----------------------------
def resource_path(name: str) -> Path:
    """
    우선순위:
    1) PyInstaller onefile의 임시 풀림 경로(sys._MEIPASS)
    2) exe가 있는 폴더(sys.executable parent)
    3) 개발 실행(.py 파일 폴더)
    """
    base = getattr(sys, "_MEIPASS", None)
    if base:
        p = Path(base) / name
        if p.exists():
            return p

    exe_dir = Path(sys.executable).resolve().parent
    p = exe_dir / name
    if p.exists():
        return p

    return Path(__file__).resolve().parent / name


# -----------------------------
# 폰트 등록 (Paperlogy)
# -----------------------------
def register_ttf(font_name: str, ttf_filename: str) -> str:
    p = resource_path(ttf_filename)
    pdfmetrics.registerFont(TTFont(font_name, str(p)))
    return font_name

# -----------------------------
# text helpers (string_w / wrap_text)
# -----------------------------
def string_w(text: str, font: str, size: float) -> float:
    return pdfmetrics.stringWidth(text, font, size)


def wrap_text(text: str, font: str, size: float, max_w: float) -> list[str]:
    """
    공백 기반 word-wrap + 단어가 너무 길면 char-wrap fallback.
    """
    if not text:
        return [""]

    words = text.split(" ")
    lines: list[str] = []
    cur = ""

    for w in words:
        test = w if not cur else cur + " " + w
        if string_w(test, font, size) <= max_w:
            cur = test
        else:
            if cur:
                lines.append(cur)

            # 단어 자체가 max_w보다 길면 문자 단위로 쪼갬
            if string_w(w, font, size) <= max_w:
                cur = w
            else:
                chunk = ""
                for ch in w:
                    t = chunk + ch
                    if string_w(t, font, size) <= max_w:
                        chunk = t
                    else:
                        if chunk:
                            lines.append(chunk)
                        chunk = ch
                cur = chunk

    if cur:
        lines.append(cur)
    return lines


# -----------------------------
# (샘플 PDF 기준) 위치 비율 캘리브레이션 값
# - base 디자인 크기: 2100 x 1789 좌표계에서 측정
# - 실제 배경 이미지 크기(W,H)에 맞춰 비율로 환산하여 사용
# -----------------------------
POS = {
    # (x0, y0, x1, y1) all as ratio of (W,H) in "top-left origin" coordinates
    "store_name": (0.11, 0.1618764673, 0.6580952381, 0.222531,),
    "date":       (0.11,         0.3812185579, 0.5604761905, 0.4427054220),
    "songs":      (0.5890476190, 0.6143096702, 0.7814285714, 0.6825041923),
    "minutes":    (0.3580952381, 0.7288999020, 0.6571428571, 0.841812,),
    "edited_songs":  (0.6276190476, 0.8356623812, 0.7454285714, 0.9038569033),
    "weeks":      (0.9414285714, 0.1001430967, 0.9447619048, 0.2212353270),
}

# 색/폰트/기준 사이즈(샘플 PDF 기준)
C_BLUE = HexColor("#0078E0")
C_BLACK = HexColor("#181819")
C_WHITE = HexColor("#EEEEEE")

BASE_W, BASE_H = 2100.0, 1789.0
BASE_SIZE_BIG = 140.0
BASE_SIZE_SMALL = 32.0


def _baseline_y_from_top(H: float, y_top: float, font_name: str, font_size: float) -> float:
    # top-origin(y_top) -> ReportLab(bottom-origin) baseline
    ascent = pdfmetrics.getAscent(font_name, font_size)
    return H - y_top - ascent


def draw_text_at_box_top(
    c: canvas.Canvas,
    W: float,
    H: float,
    key: str,
    text: str,
    font_name: str,
    font_size: float,
    color,
    align: str = "left",
    dx: float = 0.0,
    dy: float = 0.0,
):
    """
    key: POS의 bbox 비율을 사용
    dy/dx: 미세 보정(포인트 단위)
    align: left | right | center
    """
    x0r, y0r, x1r, y1r = POS[key]
    x0 = x0r * W + dx
    x1 = x1r * W + dx
    y_top = y0r * H + dy

    y = _baseline_y_from_top(H, y_top, font_name, font_size)

    c.setFillColor(color)
    c.setFont(font_name, font_size)

    if align == "right":
        c.drawRightString(x1, y, text)
    elif align == "center":
        c.drawCentredString((x0 + x1) / 2.0, y, text)
    else:
        c.drawString(x0, y, text)


def make_playlist_pdf(
    out_pdf: str,
    bg_image_filename: str,   # 예: "테스트_빈 양식.jpg"
    store_name: str,          # 예: "카페 공명 마곡책빵"
    date_range: str,          # 예: "02.03 - 02.09"
    songs_count: int,         # 예: 288
    total_minutes: int,       # 예: 954
    edited_songs: str,        # 예: 전곡
    weeks: int,               # 예: 5
):
    # 1) 배경 이미지 크기 = PDF 페이지 크기
    bg_path = resource_path(bg_image_filename)
    bg = ImageReader(str(bg_path))
    W, H = bg.getSize()

    # 2) 폰트 등록
    FONT_EXB = register_ttf("Paperlogy8ExtraBold", "Paperlogy-8ExtraBold.ttf")
    FONT_MED = register_ttf("Paperlogy5Medium", "Paperlogy-5Medium.ttf")

    # 3) 샘플 PDF 대비 크기 스케일 (배경 이미지가 약간 다르면 폰트도 같이 비례 조정)
    sx = W / BASE_W
    sy = H / BASE_H
    s = min(sx, sy)

    size_big = BASE_SIZE_BIG * s
    size_small = BASE_SIZE_SMALL * s

    # 4) PDF 생성
    c = canvas.Canvas(out_pdf, pagesize=(W, H))

    # 5) 배경 깔기 (full-bleed)
    c.drawImage(str(bg_path), 0, 0, width=W, height=H, mask="auto")

    # 6) 텍스트 올리기 (요청 폰트/색/사이즈 적용)
    # store_name: 길면 2줄로 wrap, 그만큼 아래 요소(플레이리스트/기간) dy로 밀기
    x0r, y0r, x1r, y1r = POS["store_name"]
    store_x0 = x0r * W
    store_x1 = x1r * W
    store_y_top = y0r * H
    store_max_w = store_x1 - store_x0
    store_leading = size_big * 1.05

    store_lines = wrap_text(store_name, FONT_EXB, size_big, store_max_w)
    if len(store_lines) > 2:
        # 2줄 제한 + 말줄임표(…)
        second = store_lines[1]
        ell = "…"
        while second and (string_w(second + ell, FONT_EXB, size_big) > store_max_w):
            second = second[:-1]
        store_lines = [store_lines[0], (second + ell) if second else ell]
    store_lines = store_lines[:2]

    c.setFillColor(C_BLUE)
    c.setFont(FONT_EXB, size_big)
    for i, line in enumerate(store_lines):
        y = _baseline_y_from_top(H, store_y_top + (i * store_leading)*1.3, FONT_EXB, size_big)
        c.drawString(store_x0, y, line)

    store_shift = (len(store_lines) - 1) * store_leading

    # store_name 아래에 "플레이리스트" + 기간(date_range)
    # store_name이 2줄이면 두 줄 높이만큼(=store_shift) 같이 아래로 이동
    draw_text_at_box_top(
        c, W, H,
        key="date",
        text="플레이리스트",
        font_name=FONT_EXB,
        font_size=size_big,
        color=C_BLACK,
        align="left",
        dy=(store_shift - store_leading - (len(store_lines) == 1)*(size_big * 0.30)),
    )
    draw_text_at_box_top(
        c, W, H,
        key="date",
        text=date_range,
        font_name=FONT_EXB,
        font_size=size_big,
        color=C_BLACK,
        align="left",
        dy=store_shift + (len(store_lines) - 1)*(size_big * 0.30)
        # dy=store_shift - (len(store_lines) - 1)*(size_big * 0.60),
    )

    draw_text_at_box_top(
        c, W, H,
        key="songs",
        text=f"{songs_count}곡",
        font_name=FONT_EXB,
        font_size=size_big,
        color=C_BLUE,
        align="right",   # 숫자 자릿수 바뀌어도 우측 정렬 유지
    )

    draw_text_at_box_top(
        c, W, H,
        key="minutes",
        text=f"{total_minutes}분",
        font_name=FONT_EXB,
        font_size=size_big,
        color=C_BLUE,
        align="right",   # 우측 정렬(오른쪽 설명 문구와 겹침 최소화)
    )

    draw_text_at_box_top(
        c, W, H,
        key="edited_songs",
        text=f"{edited_songs}",
        font_name=FONT_EXB,
        font_size=size_big,
        color=C_BLUE,
        align="right",
    )

    # (함께한 시간) "5"(주) : white / 32 / Medium
    # 샘플처럼 약간 띄어쓰기 포함
    # weeks 글자만 14도 회전
    x0r, y0r, x1r, y1r = POS["weeks"]
    x0 = x0r * W
    x1 = x1r * W
    y_top = y0r * H
    y = _baseline_y_from_top(H, y_top, FONT_MED, size_small)
    x_center = (x0 + x1) / 2.0

    c.saveState()
    c.setFillColor(C_WHITE)
    c.setFont(FONT_MED, size_small)
    c.translate(x_center, y)
    c.rotate(18)
    c.drawCentredString(0, 0, f"{weeks}")
    c.restoreState()

    c.showPage()
    c.save()

def pdf_to_png(pdf_path: str, out_png: str, dpi: int = 200, page_index: int = 0) -> None:
    """
    완성된 PDF를 PNG로 변환 (기본: 0번째 페이지)
    - 필요 라이브러리: PyMuPDF (pip install pymupdf)
    """
    doc = fitz.open(pdf_path)
    page = doc.load_page(page_index)
    pix = page.get_pixmap(dpi=dpi, alpha=False)
    pix.save(out_png)
    doc.close()

# 단독 테스트용...
# if __name__ == "__main__":
#     out_pdf = "테스트_카페_공명_마곡책빵_generated.pdf"
#     make_playlist_pdf(
#         out_pdf=out_pdf,
#         bg_image_filename="결과_보고서_빈_양식.jpg",
#         store_name="카페 공명 합정점 서울 작업실",
#         date_range="02.03 - 02.09",
#         songs_count=288,
#         total_minutes=954,
#         weeks=32,
#         edited_songs="전곡"
#     )
#     pdf_to_png(out_pdf, "테스트_카페_공명_마곡책빵_generated.png", dpi=200)
