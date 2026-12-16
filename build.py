#!/usr/bin/env python3
"""기준 2027 — GoodNotes PDF, Excel, Notion CSV, shop previews."""

from __future__ import annotations

import csv
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path

import fitz
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

ROOT = Path(__file__).resolve().parent
FONT_DIR = ROOT / "fonts"
DIST = ROOT / "dist"
SHOP = ROOT / "shop"
PREVIEWS = SHOP / "previews"

W, H = A4

PAPER = (0.969, 0.957, 0.933)       # #F7F4EE
INK = (0.129, 0.110, 0.094)         # #211C18
MUTED = (0.545, 0.510, 0.463)       # #8B8276
LINE = (0.851, 0.816, 0.753)        # #D9D0C0
HAIR = (0.910, 0.882, 0.835)        # #E8E1D5
ACCENT = (0.761, 0.306, 0.165)      # #C24E2A
WASH = (0.953, 0.906, 0.855)        # #F3E7DA
SUNWASH = (0.973, 0.894, 0.847)     # #F8E4D8
CARD = (0.988, 0.976, 0.957)        # #FCF9F4
WHITE = (1, 1, 1)

# 2026-06-29 우주항공청 「2027년 월력요항」. 현충일·신정은 대체공휴일 없음.
HOLIDAYS = {
    date(2027, 1, 1): "신정",
    date(2027, 2, 6): "설연휴",
    date(2027, 2, 7): "설날",
    date(2027, 2, 8): "설연휴",
    date(2027, 2, 9): "설 대체",
    date(2027, 3, 1): "삼일절",
    date(2027, 5, 1): "노동절",
    date(2027, 5, 3): "노동 대체",
    date(2027, 5, 5): "어린이날",
    date(2027, 5, 13): "부처님오신날",
    date(2027, 6, 6): "현충일",
    date(2027, 7, 17): "제헌절",
    date(2027, 7, 19): "제헌 대체",
    date(2027, 8, 15): "광복절",
    date(2027, 8, 16): "광복 대체",
    date(2027, 9, 14): "추석연휴",
    date(2027, 9, 15): "추석",
    date(2027, 9, 16): "추석연휴",
    date(2027, 10, 3): "개천절",
    date(2027, 10, 4): "개천 대체",
    date(2027, 10, 9): "한글날",
    date(2027, 10, 11): "한글 대체",
    date(2027, 12, 25): "성탄절",
    date(2027, 12, 27): "성탄 대체",
}

DOW = "월화수목금토일"
MONTHS = ["1월", "2월", "3월", "4월", "5월", "6월", "7월", "8월", "9월", "10월", "11월", "12월"]


def rgb(canvas_obj, color):
    canvas_obj.setFillColorRGB(*color)


def stroke(canvas_obj, color):
    canvas_obj.setStrokeColorRGB(*color)


def hex_of(color):
    return "".join(f"{int(round(c * 255)):02X}" for c in color)


def weeks_of_planner():
    start = date(2026, 12, 28)  # Monday of the week that contains 2027-01-01
    weeks = []
    d = start
    n = 1
    while d <= date(2027, 12, 31):
        days = [d + timedelta(days=i) for i in range(7)]
        weeks.append({"n": n, "start": d, "days": days, "key": f"week-{n}"})
        n += 1
        d += timedelta(days=7)
    return weeks


def month_matrix(year, month):
    first = date(year, month, 1)
    nxt = date(year + 1, 1, 1) if month == 12 else date(year, month + 1, 1)
    last = nxt - timedelta(days=1)
    start = first - timedelta(days=first.weekday())
    end = last + timedelta(days=(6 - last.weekday()))
    weeks = []
    d = start
    while d <= end:
        weeks.append([d + timedelta(days=i) for i in range(7)])
        d += timedelta(days=7)
    return weeks


def anchor_month(days):
    counts = {}
    for d in days:
        if d.year == 2027:
            counts[d.month] = counts.get(d.month, 0) + 1
    return max(counts, key=counts.get)


def fmt_range(days):
    a, b = days[0], days[-1]
    if a.year == b.year and a.month == b.month:
        return f"{a.month}.{a.day} – {b.day}"
    if a.year == b.year:
        return f"{a.month}.{a.day} – {b.month}.{b.day}"
    return f"{a.year}.{a.month}.{a.day} – {b.month}.{b.day}"


def quarter_of(month):
    return (month - 1) // 3 + 1


class Book:
    def __init__(self, path):
        self.c = canvas.Canvas(str(path), pagesize=A4, pageCompression=1)
        self.c.setTitle("기준 2027")
        self.c.setAuthor("기준")
        self.c.setSubject("굿노트·인쇄용 2027 주간 플래너")
        self.page_index = {}
        self._open = False

    def start(self, key, outline=None, level=0):
        if self._open:
            self.c.showPage()
        self._open = True
        rgb(self.c, PAPER)
        self.c.rect(0, 0, W, H, fill=1, stroke=0)
        self.c.bookmarkPage(key, fit="XYZ", left=0, top=H, zoom=0)
        if outline:
            self.c.addOutlineEntry(outline, key, level=level, closed=False)
        self.page_index[key] = self.c.getPageNumber() - 1

    def finish(self):
        if self._open:
            self.c.showPage()
            self._open = False
        self.c.save()

    def link(self, key, x, y, w, h):
        if w <= 1 or h <= 1:
            return
        self.c.linkAbsolute(
            "",
            key,
            Rect=(x, y, x + w, y + h),
            Border="[0 0 0]",
            thickness=0,
        )

    def text(self, s, x, y, font, size, color=INK):
        rgb(self.c, color)
        self.c.setFont(font, size)
        self.c.drawString(x, y, s)

    def text_right(self, s, x, y, font, size, color=INK):
        rgb(self.c, color)
        self.c.setFont(font, size)
        self.c.drawRightString(x, y, s)

    def text_center(self, s, cx, y, font, size, color=INK):
        rgb(self.c, color)
        self.c.setFont(font, size)
        self.c.drawCentredString(cx, y, s)

    def width(self, s, font, size):
        return self.c.stringWidth(s, font, size)

    def rail(self, active):
        items = [("year", "연")]
        items += [(f"month-{m}", str(m)) for m in range(1, 13)]
        items += [("contents", "목")]
        top, bottom, gap = 808, 36, 3.2
        n = len(items)
        h = (top - bottom - gap * (n - 1)) / n
        x, rw = 576, 16
        y_top = top
        for key, label in items:
            y = y_top - h
            on = key == active
            rgb(self.c, ACCENT if on else CARD)
            stroke(self.c, ACCENT if on else LINE)
            self.c.setLineWidth(0.4)
            self.c.roundRect(x, y, rw, h, 2, fill=1, stroke=1)
            self.text_center(label, x + rw / 2, y + h / 2 - 3.1, "PS" if on else "P", 7.5, WHITE if on else MUTED)
            self.link(key, x - 2, y, rw + 4, h)
            y_top = y - gap

    def writing_lines(self, x, top, w, n, gap, color=LINE):
        stroke(self.c, color)
        self.c.setLineWidth(0.45)
        y = top
        for _ in range(n):
            y -= gap
            self.c.line(x, y, x + w, y)
        return y

    def checkbox(self, x, y, s=8.5):
        stroke(self.c, MUTED)
        self.c.setLineWidth(0.7)
        self.c.rect(x, y, s, s, fill=0, stroke=1)


def register_fonts():
    faces = {
        "P": "Pretendard-Regular.ttf",
        "PM": "Pretendard-Medium.ttf",
        "PS": "Pretendard-SemiBold.ttf",
        "PB": "Pretendard-Bold.ttf",
    }
    for name, file in faces.items():
        pdfmetrics.registerFont(TTFont(name, str(FONT_DIR / file)))


def draw_cover(book: Book):
    book.start("cover", "표지")
    c = book.c
    stroke(c, LINE)
    c.setLineWidth(0.8)
    c.rect(18, 18, W - 36, H - 36, fill=0, stroke=1)
    stroke(c, ACCENT)
    c.setLineWidth(1.4)
    c.line(46, 470, 118, 470)
    book.text("2027", 46, 488, "PM", 13, ACCENT)
    book.text("기준", 42, 392, "PB", 86, INK)
    book.text("한 주에 기준 하나.", 48, 348, "PM", 16, INK)
    book.text("일과 생활을 같은 주에 적는 플래너.", 48, 324, "P", 11, MUTED)
    book.text("월요일에 한 줄을 적고, 그 줄에 없는 일은 빼세요.", 48, 306, "P", 11, MUTED)

    y = 168
    for label in ("굿노트", "인쇄용 PDF", "엑셀", "노션"):
        book.text(label, 48, y, "PS", 9, INK)
        y -= 16
    book.text("공휴일 · 대체공휴일 반영", 48, 78, "P", 8.5, MUTED)
    book.text("펼치기", W - 118, 78, "PS", 10, ACCENT)
    book.link("contents", W - 126, 68, 70, 22)


def draw_contents(book: Book, weeks):
    book.start("contents", "목차와 쓰는 법")
    book.rail("contents")
    book.text("목차", 32, 792, "PB", 28)
    book.text("오른쪽 가장자리의 숫자 탭이 각 달로 갑니다.", 32, 768, "P", 10, MUTED)

    steps = [
        ("1", "월요일", "‘이번 주 기준’에 한 줄만 적습니다. 그 줄이 이번 주의 필터입니다."),
        ("2", "매일", "해당 요일 칸만 채웁니다. 못 한 일은 오른쪽 ‘남긴 일’로 넘깁니다."),
        ("3", "일요일", "한 줄로 주를 닫습니다. 달의 마지막 주에는 아래 돈 칸을 채웁니다."),
    ]
    y = 730
    for num, title, body in steps:
        rgb(book.c, ACCENT)
        book.c.circle(44, y + 4, 9, fill=1, stroke=0)
        book.text_center(num, 44, y, "PS", 9, WHITE)
        book.text(title, 64, y + 4, "PS", 12, INK)
        book.text(body, 64, y - 14, "P", 9.5, MUTED)
        y -= 52

    book.text("바로 가기", 32, y + 6, "PS", 11, INK)
    links = [
        ("올해의 기준", "intent"),
        ("한 해 달력", "year"),
        ("1분기 돌아보기", "quarter-1"),
        ("2분기 돌아보기", "quarter-2"),
        ("3분기 돌아보기", "quarter-3"),
        ("4분기 돌아보기", "quarter-4"),
        ("첫 주", weeks[0]["key"]),
        ("메모", "notes-1"),
    ]
    col_w = 250
    top = y - 22
    for i, (label, key) in enumerate(links):
        col = i // 4
        row = i % 4
        x = 32 + col * col_w
        yy = top - row * 34
        rgb(book.c, CARD)
        stroke(book.c, LINE)
        book.c.setLineWidth(0.6)
        book.c.roundRect(x, yy - 8, 232, 26, 3, fill=1, stroke=1)
        book.text(label, x + 12, yy - 1, "PM", 10, INK)
        book.text("→", x + 208, yy - 1, "PS", 10, ACCENT)
        book.link(key, x, yy - 8, 232, 26)

    month_title_y = top - 4 * 34 - 16
    book.text("달", 32, month_title_y, "PS", 11, INK)
    first = month_title_y - 30
    for m in range(1, 13):
        col = (m - 1) % 4
        row = (m - 1) // 4
        x = 32 + col * 134
        yy = first - row * 38
        rgb(book.c, CARD)
        stroke(book.c, LINE)
        book.c.setLineWidth(0.6)
        book.c.roundRect(x, yy, 124, 30, 3, fill=1, stroke=1)
        book.text(MONTHS[m - 1], x + 12, yy + 10, "PS", 11, INK)
        book.link(f"month-{m}", x, yy, 124, 30)

    note_top = first - 2 * 38 - 16
    rgb(book.c, CARD)
    stroke(book.c, LINE)
    book.c.setLineWidth(0.6)
    book.c.roundRect(32, note_top - 68, 530, 68, 4, fill=1, stroke=1)
    notes = [
        "달은 오른쪽 탭에서도 열립니다. 달력의 날짜를 누르면 그 주 페이지로 이동합니다.",
        "굿노트: 새로 가져오기 → 이 PDF. 인쇄는 A4, 여백 없음, 양면은 짧은 면 넘김.",
        "공휴일은 2026년 6월 29일 우주항공청 월력요항 기준. 현충일·신정은 대체공휴일이 없습니다.",
    ]
    yy = note_top - 16
    for line in notes:
        book.text(line, 46, yy, "P", 8, MUTED)
        yy -= 16


def draw_intent(book: Book):
    book.start("intent", "올해의 기준")
    book.rail(None)
    book.text("올해의 기준", 32, 792, "PB", 26)
    book.text("한 단어로 적으면, 매주 그 단어로 돌아옵니다.", 32, 768, "P", 10, MUTED)

    rgb(book.c, CARD)
    stroke(book.c, LINE)
    book.c.setLineWidth(0.7)
    book.c.roundRect(32, 628, 530, 118, 4, fill=1, stroke=1)
    book.text("올해의 한 단어", 48, 718, "PS", 9, ACCENT)
    stroke(book.c, LINE)
    book.c.setLineWidth(0.5)
    book.c.line(48, 668, 530, 668)

    def stack(title, items, x, y, w, h):
        rgb(book.c, CARD)
        stroke(book.c, LINE)
        book.c.setLineWidth(0.6)
        book.c.roundRect(x, y, w, h, 4, fill=1, stroke=1)
        book.text(title, x + 14, y + h - 22, "PS", 11, INK)
        yy = y + h - 48
        for i, item in enumerate(items, start=1):
            book.text(f"{i}", x + 14, yy, "PS", 10, ACCENT)
            book.text(item, x + 32, yy, "P", 10, MUTED)
            stroke(book.c, LINE)
            book.c.setLineWidth(0.45)
            book.c.line(x + 32, yy - 6, x + w - 16, yy - 6)
            yy -= 36

    stack("지키려는 것", ["", "", ""], 32, 400, 256, 208)
    stack("내려놓을 것", ["", "", ""], 306, 400, 256, 208)

    book.text("분기가 끝나면 돌아보기 페이지로 갑니다.", 32, 372, "P", 9, MUTED)
    labels = ["1분기  1–3월", "2분기  4–6월", "3분기  7–9월", "4분기  10–12월"]
    for i, label in enumerate(labels):
        x = 32 + (i % 2) * 274
        y = 300 - (i // 2) * 78
        rgb(book.c, CARD)
        stroke(book.c, LINE)
        book.c.setLineWidth(0.6)
        book.c.roundRect(x, y, 260, 64, 4, fill=1, stroke=1)
        book.text(label, x + 14, y + 40, "PS", 11, INK)
        book.text("돌아보기", x + 14, y + 20, "P", 9, ACCENT)
        book.link(f"quarter-{i+1}", x, y, 260, 64)


def draw_year(book: Book, week_by_date):
    book.start("year", "한 해")
    book.rail("year")
    book.text("2027", 32, 800, "PB", 26)
    book.text("날짜를 누르면 그 달로 갑니다.", 118, 808, "P", 9, MUTED)

    left, right = 32, 562
    gap_x, gap_y = 8, 8
    cols = 4
    cw = (right - left - gap_x * (cols - 1)) / cols
    top = 778
    bottom = 40
    rows = 3
    ch = (top - bottom - gap_y * (rows - 1)) / rows

    for m in range(1, 13):
        col = (m - 1) % 4
        row = (m - 1) // 4
        x = left + col * (cw + gap_x)
        y = top - (row + 1) * ch - row * gap_y
        rgb(book.c, CARD)
        stroke(book.c, LINE)
        book.c.setLineWidth(0.5)
        book.c.roundRect(x, y, cw, ch, 3, fill=1, stroke=1)
        book.text(MONTHS[m - 1], x + 8, y + ch - 16, "PS", 10, INK)
        matrix = month_matrix(2027, m)
        dow_y = y + ch - 30
        cell_w = (cw - 12) / 7
        for i, name in enumerate(DOW):
            color = ACCENT if i == 6 else MUTED
            book.text_center(name, x + 6 + cell_w * i + cell_w / 2, dow_y, "P", 6, color)
        grid_top = dow_y - 4
        row_h = (grid_top - (y + 6)) / max(len(matrix), 1)
        for r, week in enumerate(matrix):
            for c_i, d in enumerate(week):
                cx = x + 6 + cell_w * c_i + cell_w / 2
                cy = grid_top - (r + 1) * row_h + 4
                in_month = d.month == m and d.year == 2027
                holiday = d in HOLIDAYS and in_month
                if not in_month:
                    color = HAIR
                elif holiday or d.weekday() == 6:
                    color = ACCENT
                else:
                    color = INK
                book.text_center(str(d.day), cx, cy, "PS" if holiday else "P", 6.5, color)
                if holiday:
                    rgb(book.c, ACCENT)
                    book.c.circle(cx, cy - 3.2, 0.8, fill=1, stroke=0)
        book.link(f"month-{m}", x, y, cw, ch)
        _ = week_by_date  # dates stay consistent with weekly pages


def draw_month(book: Book, month, week_by_date):
    book.start(f"month-{month}", f"{month}월", level=1)
    book.rail(f"month-{month}")
    book.text(f"{month}월", 32, 786, "PB", 32)
    book.text("2027", 32 + book.width(f"{month}월", "PB", 32) + 10, 794, "PM", 12, MUTED)
    q = quarter_of(month)
    book.text_right(f"{q}분기 돌아보기", 562, 794, "PS", 9, ACCENT)
    book.link(f"quarter-{q}", 470, 786, 92, 18)

    parts = [f"{HOLIDAYS[d]} {d.month}/{d.day}" for d in sorted(HOLIDAYS) if d.month == month]
    line = "   ·   ".join(parts)
    if line:
        book.text(line, 32, 762, "P", 8, ACCENT)
        grid_top = 742
    else:
        grid_top = 758

    left, right = 32, 562
    grid_bottom = 156
    matrix = month_matrix(2027, month)
    col_w = (right - left) / 7
    header_h = 16
    row_h = (grid_top - header_h - grid_bottom) / len(matrix)

    for i, name in enumerate(DOW):
        x = left + col_w * i
        if i >= 5:
            rgb(book.c, WASH if i == 5 else SUNWASH)
            book.c.rect(x, grid_bottom, col_w, grid_top - header_h - grid_bottom, fill=1, stroke=0)
        color = ACCENT if i == 6 else (MUTED if i == 5 else INK)
        book.text_center(name, x + col_w / 2, grid_top - 12, "PS", 8, color)

    stroke(book.c, LINE)
    book.c.setLineWidth(0.4)
    for r in range(len(matrix) + 1):
        y = grid_top - header_h - r * row_h
        book.c.line(left, y, right, y)
    for c_i in range(8):
        x = left + col_w * c_i
        book.c.line(x, grid_bottom, x, grid_top - header_h)

    for r, week in enumerate(matrix):
        for c_i, d in enumerate(week):
            x = left + col_w * c_i
            y = grid_top - header_h - (r + 1) * row_h
            in_month = d.month == month and d.year == 2027
            holiday = HOLIDAYS.get(d) if in_month else None
            if holiday:
                book.text(str(d.day), x + 5, y + row_h - 16, "PS", 11, ACCENT)
                label = holiday
                size = 6.4
                while size > 5 and book.width(label, "P", size) > col_w - 8:
                    size -= 0.3
                book.text(label, x + 5, y + row_h - 28, "P", size, ACCENT)
            else:
                color = MUTED if not in_month else (ACCENT if d.weekday() == 6 else INK)
                book.text(str(d.day), x + 5, y + row_h - 16, "P", 11, color)
            wk = week_by_date.get(d)
            if wk and in_month:
                book.link(wk["key"], x, y, col_w, row_h)

    cards = [
        ("이번 달의 기준", 3),
        ("지킬 날짜", 3),
        ("돈", 3),
    ]
    gap = 8
    cw = (right - left - gap * 2) / 3
    for i, (title, n) in enumerate(cards):
        x = left + i * (cw + gap)
        y = 32
        h = 112
        rgb(book.c, CARD)
        stroke(book.c, LINE)
        book.c.setLineWidth(0.6)
        book.c.roundRect(x, y, cw, h, 3, fill=1, stroke=1)
        book.text(title, x + 10, y + h - 16, "PS", 9, ACCENT)
        if title == "돈":
            labels = ["들어온 돈", "나간 돈", "남긴 돈"]
            yy = y + h - 36
            for lab in labels:
                book.text(lab, x + 10, yy, "P", 8, MUTED)
                stroke(book.c, LINE)
                book.c.setLineWidth(0.4)
                book.c.line(x + 62, yy, x + cw - 10, yy)
                yy -= 22
        else:
            book.writing_lines(x + 10, y + h - 24, cw - 20, n, 22)


def draw_quarter(book: Book, q):
    book.start(f"quarter-{q}", f"{q}분기", level=1)
    book.rail(None)
    span = {1: "1–3월", 2: "4–6월", 3: "7–9월", 4: "10–12월"}[q]
    book.text(f"{q}분기", 32, 792, "PB", 28)
    book.text(span, 32 + book.width(f"{q}분기", "PB", 28) + 12, 800, "PM", 12, MUTED)
    book.text("숫자를 채우기 전에, 기준을 지켰는지부터 적습니다.", 32, 766, "P", 10, MUTED)

    blocks = [
        (730, 150, "이 분기의 기준", "석 달 전에 적었던 한 줄을 다시 적습니다."),
        (560, 150, "지킨 것", "기준 때문에 실제로 한 일."),
        (390, 150, "빼도 된 것", "안 해도 분기가 굴러간 일."),
        (220, 150, "다음 분기에 남기는 한 줄", "다음 첫 월요일의 기준이 됩니다."),
    ]
    for top, h, title, hint in blocks:
        y = top - h
        rgb(book.c, CARD)
        stroke(book.c, LINE)
        book.c.setLineWidth(0.6)
        book.c.roundRect(32, y, 530, h, 4, fill=1, stroke=1)
        book.text(title, 46, top - 20, "PS", 11, INK)
        book.text(hint, 46, top - 36, "P", 8, MUTED)
        book.writing_lines(46, top - 46, 500, 3, 26)

    first_month = (q - 1) * 3 + 1
    book.text(f"{first_month}월로", 32, 48, "PS", 10, ACCENT)
    book.link(f"month-{first_month}", 28, 40, 70, 20)


def draw_week(book: Book, week, prev_key, next_key):
    book.start(week["key"])
    days = week["days"]
    month = anchor_month(days)
    book.rail(f"month-{month}")
    book.text(fmt_range(days), 32, 792, "PB", 22)
    book.text_right(f"{week['n']}주", 500, 796, "PS", 11, ACCENT)
    book.text_right(MONTHS[month - 1], 562, 796, "PS", 11, INK)
    book.link(f"month-{month}", 512, 788, 52, 18)

    note = ""
    if days[0].year < 2027:
        note = "2026년 12월이 포함된 첫 주입니다."
    elif days[-1].year > 2027:
        note = "2028년 1월이 포함된 마지막 주입니다."
    if note:
        book.text(note, 32, 774, "P", 7.5, MUTED)
        rule_y = 762
    else:
        rule_y = 776

    book.text("이번 주 기준", 32, rule_y - 2, "PS", 8, ACCENT)
    stroke(book.c, ACCENT)
    book.c.setLineWidth(0.7)
    book.c.line(92, rule_y - 4, 562, rule_y - 4)

    top = rule_y - 14
    bottom = 54
    left = 32
    split = 404
    row_h = (top - bottom) / 7
    rows = []
    for i, d in enumerate(days):
        y = top - (i + 1) * row_h
        holiday = HOLIDAYS.get(d) if d.year == 2027 else None
        rows.append((y, d, holiday))
        if d.weekday() == 6 or holiday:
            rgb(book.c, SUNWASH)
            book.c.rect(left, y, split - left, row_h, fill=1, stroke=0)
        elif d.weekday() == 5:
            rgb(book.c, WASH)
            book.c.rect(left, y, split - left, row_h, fill=1, stroke=0)

    for y, d, holiday in rows:
        name_color = ACCENT if d.weekday() == 6 or holiday else MUTED
        num_color = MUTED if d.year != 2027 else (ACCENT if d.weekday() == 6 or holiday else INK)
        mid = y + row_h / 2
        book.text(DOW[d.weekday()], 40, mid + 8, "PS", 8, name_color)
        book.text(str(d.day), 40, mid - 12, "PB", 15, num_color)
        line_x = 84
        line_right = split - 8
        band_bottom = y + 8
        if holiday:
            book.text(holiday, line_x, mid + 5, "PS", 8, ACCENT)
            band_top = mid - 8
            slots = 3
        else:
            band_top = y + row_h - 8
            slots = 4
        gap = (band_top - band_bottom) / slots
        stroke(book.c, LINE)
        book.c.setLineWidth(0.45)
        for s in range(1, slots + 1):
            ly = band_top - s * gap
            book.c.line(line_x, ly, line_right, ly)

    stroke(book.c, LINE)
    book.c.setLineWidth(0.8)
    for i in range(8):
        book.c.line(left, top - i * row_h, split, top - i * row_h)
    book.c.line(split + 8, bottom, split + 8, top)

    col_x = split + 18
    col_r = 558
    bands = [top - i * (top - bottom) / 4 for i in range(5)]

    def side_title(text, y, color=INK):
        book.text(text, col_x, y, "PS", 8.5, color)

    def side_checks(title, y0, y1, count):
        side_title(title, y0 - 12)
        gap = (y0 - 18 - y1) / count
        for i in range(count):
            yy = y0 - 26 - i * gap
            book.checkbox(col_x, yy, 8)
            stroke(book.c, LINE)
            book.c.setLineWidth(0.4)
            book.c.line(col_x + 14, yy + 1, col_r, yy + 1)

    side_checks("할 일", bands[0], bands[1] + 4, 5)
    side_checks("습관", bands[1], bands[2] + 4, 4)
    side_title("남긴 일", bands[2] - 2)
    line_top = bands[2] - 14
    line_bottom = bands[3] + 40
    book.writing_lines(col_x, line_top, col_r - col_x, 3, (line_top - line_bottom) / 3)
    side_title("한 줄 닫기", bands[3] + 26, ACCENT)
    stroke(book.c, ACCENT)
    book.c.setLineWidth(0.7)
    book.c.line(col_x, bands[3] + 14, col_r, bands[3] + 14)

    def nav(label, key, cx, enabled):
        book.text_center(label, cx, 32, "PS", 9, INK if enabled else HAIR)
        if enabled and key:
            book.link(key, cx - 36, 24, 72, 18)

    nav("지난 주", prev_key, 90, prev_key is not None)
    nav(MONTHS[month - 1], f"month-{month}", 297, True)
    nav("다음 주", next_key, 500, next_key is not None)


def draw_notes(book: Book, index, total):
    key = f"notes-{index}"
    book.start(key, "메모" if index == 1 else None, level=1)
    book.rail(None)
    book.text("메모", 32, 800, "PB", 18)
    book.text_right(f"{index:02d}  /  {total:02d}", 562, 804, "PM", 9, MUTED)
    prev_key = f"notes-{index-1}" if index > 1 else None
    next_key = f"notes-{index+1}" if index < total else None
    if prev_key:
        book.text("이전", 32, 778, "PS", 8, ACCENT)
        book.link(prev_key, 28, 770, 36, 16)
    if next_key:
        book.text_right("다음", 562, 778, "PS", 8, ACCENT)
        book.link(next_key, 520, 770, 44, 16)

    left, right = 40, 556
    top, bottom = 756, 40
    gap = 18
    rgb(book.c, (0.78, 0.74, 0.68))
    y = top
    while y >= bottom:
        x = left
        while x <= right:
            book.c.circle(x, y, 0.55, fill=1, stroke=0)
            x += gap
        y -= gap


def build_pdf(weeks, week_by_date):
    DIST.mkdir(parents=True, exist_ok=True)
    path = DIST / "gijun-2027-goodnotes.pdf"
    book = Book(path)
    draw_cover(book)
    draw_contents(book, weeks)
    draw_intent(book)
    draw_year(book, week_by_date)
    for month in range(1, 13):
        draw_month(book, month, week_by_date)
    for q in range(1, 5):
        draw_quarter(book, q)
    for i, week in enumerate(weeks):
        prev_key = weeks[i - 1]["key"] if i else None
        next_key = weeks[i + 1]["key"] if i < len(weeks) - 1 else None
        draw_week(book, week, prev_key, next_key)
    note_count = 8
    for i in range(1, note_count + 1):
        draw_notes(book, i, note_count)
    book.finish()
    return path, book.page_index


def fill_solid(hex_color):
    return PatternFill("solid", fgColor=hex_color)


def apply_header(ws, headers, widths):
    fill = fill_solid(hex_of(ACCENT))
    font = Font(name="Apple SD Gothic Neo", bold=True, color="FFFFFF", size=11)
    thin = Border(
        left=Side(style="thin", color="E7DCCB"),
        right=Side(style="thin", color="E7DCCB"),
        top=Side(style="thin", color="E7DCCB"),
        bottom=Side(style="thin", color="E7DCCB"),
    )
    for col, (header, width) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(1, col, header)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(col)].width = width
        cell.border = thin
    ws.row_dimensions[1].height = 22
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
    ws.freeze_panes = "A2"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.tabColor = hex_of(ACCENT)
    return thin


def input_border():
    color = "E7DCCB"
    side = Side(style="thin", color=color)
    return Border(left=side, right=side, top=side, bottom=side)


def build_xlsx(weeks):
    wb = Workbook()
    ink = Font(name="Apple SD Gothic Neo", size=11, color="211C18")
    muted = Font(name="Apple SD Gothic Neo", size=11, color="8B8276")
    title_font = Font(name="Apple SD Gothic Neo", size=20, bold=True, color="211C18")
    label_font = Font(name="Apple SD Gothic Neo", size=11, bold=True, color="C24E2A")
    thin = input_border()
    card = fill_solid("FCF9F4")
    soft = fill_solid("F8E4D8")

    ws = wb.active
    ws.title = "안내"
    ws.sheet_properties.tabColor = "211C18"
    ws["A1"] = "기준 2027"
    ws["A1"].font = title_font
    ws["A2"] = "엑셀에서도 같은 기준을 씁니다. 월요일에 한 줄, 그 줄에 없는 일은 적지 않습니다."
    ws["A2"].font = muted
    lines = [
        "1. 대시보드의 기준일을 오늘로 맞춥니다. 그 날이 들어 있는 주가 주간 시트에서 표시됩니다.",
        "2. 주간 시트의 ‘기준’ 칸에 이번 주 한 줄을 적습니다.",
        "3. 할 일, 습관, 가계는 필요할 때만 채웁니다. 가계의 구분에는 수입 또는 지출만 씁니다.",
        "4. 달력 시트의 공휴일은 2026년 6월 29일 우주항공청 월력요항 기준입니다.",
        "5. 굿노트 PDF와 같은 주 번호입니다. 1주는 2026-12-28에 시작합니다.",
    ]
    for i, line in enumerate(lines):
        cell = ws.cell(4 + i, 1, line)
        cell.font = ink
    ws.column_dimensions["A"].width = 110
    ws.row_dimensions[1].height = 28
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.paperSize = ws.PAPERSIZE_A4

    dash = wb.create_sheet("대시보드", 0)
    dash.sheet_properties.tabColor = hex_of(ACCENT)
    dash["A1"] = "기준 2027"
    dash["A1"].font = title_font
    dash.merge_cells("A1:B1")
    rows = [
        (3, "기준일", date(2027, 1, 1)),
        (4, "기준을 적은 주", '=COUNTA(주간!E2:E60)'),
        (5, "전체 주", f"={len(weeks)}"),
        (6, "수입", '=SUMIF(가계!B:B,"수입",가계!D:D)'),
        (7, "지출", '=SUMIF(가계!B:B,"지출",가계!D:D)'),
        (8, "남긴 돈", "=B6-B7"),
    ]
    for r, label, value in rows:
        dash.cell(r, 1, label).font = label_font
        cell = dash.cell(r, 2, value)
        cell.font = Font(name="Apple SD Gothic Neo", size=14, bold=True, color="211C18")
        cell.fill = card
        cell.border = thin
        cell.alignment = Alignment(horizontal="left")
    dash["B3"].number_format = "YYYY-MM-DD"
    dash["B6"].number_format = '#,##0'
    dash["B7"].number_format = '#,##0'
    dash["B8"].number_format = '#,##0'
    dash["A10"] = "기준일을 바꾸면 주간 시트에서 그 주 행이 표시됩니다."
    dash["A10"].font = muted
    dash.column_dimensions["A"].width = 22
    dash.column_dimensions["B"].width = 28
    dash.page_setup.fitToPage = True
    dash.page_setup.fitToWidth = 1
    dash.page_setup.fitToHeight = 1
    dash.page_setup.paperSize = dash.PAPERSIZE_A4
    dash.row_dimensions[1].height = 28

    cal = wb.create_sheet("달력")
    cal_headers = ["날짜", "요일", "공휴일", "주차", "메모"]
    border = apply_header(cal, cal_headers, [16, 10, 16, 10, 40])
    week_no = {}
    for week in weeks:
        for d in week["days"]:
            week_no[d] = week["n"]
    d = date(2027, 1, 1)
    row = 2
    while d.year == 2027:
        cal.cell(row, 1, d).number_format = "YYYY-MM-DD"
        cal.cell(row, 2, DOW[d.weekday()])
        cal.cell(row, 3, HOLIDAYS.get(d, ""))
        cal.cell(row, 4, week_no.get(d, ""))
        cal.cell(row, 5, "")
        for col in range(1, 6):
            cell = cal.cell(row, col)
            cell.font = Font(name="Apple SD Gothic Neo", size=11, color="C24E2A" if d in HOLIDAYS or d.weekday() == 6 else "211C18")
            cell.border = border
            cell.alignment = Alignment(vertical="center")
            if d.weekday() >= 5:
                cell.fill = fill_solid("F8E4D8" if d.weekday() == 6 or d in HOLIDAYS else "F3E7DA")
        cal.row_dimensions[row].height = 18
        row += 1
        d += timedelta(days=1)
    cal.auto_filter.ref = f"A1:E{row-1}"

    weekly = wb.create_sheet("주간")
    headers = ["주차", "시작", "끝", "달", "기준", "우선 1", "우선 2", "우선 3", "한 줄 닫기"]
    border = apply_header(weekly, headers, [8, 14, 14, 8, 36, 22, 22, 22, 28])
    for i, week in enumerate(weeks):
        r = i + 2
        values = [
            week["n"],
            week["start"],
            week["days"][-1],
            anchor_month(week["days"]),
            "",
            "",
            "",
            "",
            "",
        ]
        for col, value in enumerate(values, start=1):
            cell = weekly.cell(r, col, value)
            cell.font = ink
            cell.border = border
            cell.alignment = Alignment(vertical="center")
        weekly.cell(r, 2).number_format = "YYYY-MM-DD"
        weekly.cell(r, 3).number_format = "YYYY-MM-DD"
        weekly.row_dimensions[r].height = 20
    last = len(weeks) + 1
    weekly.conditional_formatting.add(
        f"A2:I{last}",
        FormulaRule(formula=["AND($B2<=대시보드!$B$3,$C2>=대시보드!$B$3)"], fill=soft),
    )
    weekly.auto_filter.ref = f"A1:I{last}"

    tasks = wb.create_sheet("할일")
    border = apply_header(tasks, ["할 일", "날짜", "영역", "상태", "메모"], [36, 14, 12, 12, 28])
    dv_area = DataValidation(type="list", formula1='"일,생활"', allow_blank=True)
    dv_state = DataValidation(type="list", formula1='"할 일,하는 중,완료"', allow_blank=True)
    tasks.add_data_validation(dv_area)
    tasks.add_data_validation(dv_state)
    dv_area.add("C2:C80")
    dv_state.add("D2:D80")
    for r in range(2, 41):
        for col in range(1, 6):
            cell = tasks.cell(r, col, "")
            cell.border = border
            cell.font = ink
        tasks.cell(r, 2).number_format = "YYYY-MM-DD"

    habit = wb.create_sheet("습관")
    habit_headers = ["습관"] + [f"{m}월" for m in range(1, 13)] + ["합계"]
    border = apply_header(habit, habit_headers, [18] + [8] * 12 + [10])
    for r in range(2, 10):
        for col in range(1, 15):
            cell = habit.cell(r, col, "")
            cell.border = border
            cell.font = ink
            cell.alignment = Alignment(horizontal="center")
        habit.cell(r, 1).alignment = Alignment(horizontal="left")
        habit.cell(r, 14, f"=SUM(B{r}:M{r})")
        habit.cell(r, 14).font = Font(name="Apple SD Gothic Neo", size=11, bold=True, color="211C18")

    money = wb.create_sheet("가계")
    border = apply_header(money, ["날짜", "구분", "항목", "금액", "메모"], [14, 12, 20, 14, 28])
    dv_kind = DataValidation(type="list", formula1='"수입,지출"', allow_blank=True)
    money.add_data_validation(dv_kind)
    dv_kind.add("B2:B500")
    for r in range(2, 80):
        for col in range(1, 6):
            cell = money.cell(r, col, None)
            cell.border = border
            cell.font = ink
        money.cell(r, 1).number_format = "YYYY-MM-DD"
        money.cell(r, 4).number_format = '#,##0'

    year = wb.create_sheet("올해", 1)
    year.sheet_properties.tabColor = "211C18"
    year["A1"] = "올해의 기준"
    year["A1"].font = title_font
    year["A3"] = "한 단어"
    year["A3"].font = label_font
    year["B3"] = ""
    year["B3"].fill = card
    year["B3"].border = thin
    year["B3"].font = Font(name="Apple SD Gothic Neo", size=16, bold=True)
    for col_title, start in (("지키려는 것", 5), ("내려놓을 것", 10)):
        year.cell(start, 1, col_title).font = label_font
        for i in range(3):
            cell = year.cell(start + 1 + i, 1, "")
            cell.fill = card
            cell.border = thin
            cell.font = ink
    year.column_dimensions["A"].width = 40
    year.column_dimensions["B"].width = 28
    year.page_setup.fitToPage = True
    year.page_setup.fitToWidth = 1
    year.page_setup.fitToHeight = 1
    year.page_setup.paperSize = year.PAPERSIZE_A4

    path = DIST / "gijun-2027.xlsx"
    wb.save(path)
    return path


def write_csv(path, headers, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        writer.writerows(rows)


def build_notion(weeks):
    folder = DIST / "notion"
    write_csv(
        folder / "올해.csv",
        ["항목", "내용"],
        [["한 단어", ""], ["지키려는 것 1", ""], ["지키려는 것 2", ""], ["지키려는 것 3", ""],
         ["내려놓을 것 1", ""], ["내려놓을 것 2", ""], ["내려놓을 것 3", ""]],
    )
    write_csv(
        folder / "월간.csv",
        ["월", "기준", "지킬 날짜", "들어온 돈", "나간 돈", "남긴 돈"],
        [[f"{m}월", "", "", "", "", ""] for m in range(1, 13)],
    )
    write_csv(
        folder / "주간.csv",
        ["주차", "시작", "끝", "달", "기준", "우선 1", "우선 2", "우선 3", "한 줄 닫기"],
        [
            [w["n"], w["start"].isoformat(), w["days"][-1].isoformat(), anchor_month(w["days"]), "", "", "", "", ""]
            for w in weeks
        ],
    )
    write_csv(folder / "할일.csv", ["할 일", "날짜", "영역", "상태", "메모"], [])
    write_csv(
        folder / "습관.csv",
        ["습관"] + [f"{m}월" for m in range(1, 13)],
        [],
    )
    write_csv(folder / "가계.csv", ["날짜", "구분", "항목", "금액", "메모"], [])
    return folder


GUIDE = """기준 2027 쓰는 법

이 파일은 굿노트 PDF, 엑셀, 노션 CSV가 같은 주 번호를 씁니다.
한 주는 월요일에 시작해 일요일에 끝납니다. 1주는 2026년 12월 28일입니다.

굿노트
1. 굿노트에서 새 노트북으로 가져오기를 누릅니다.
2. 굿노트-PDF.pdf 를 선택합니다.
3. 오른쪽 탭의 숫자를 누르면 그 달로 이동합니다.
4. 달력의 날짜를 누르면 그 주 페이지로 이동합니다.
5. 월요일에 ‘이번 주 기준’ 한 줄만 적습니다. 그 줄에 없는 일은 적지 않습니다.

인쇄
A4, 여백 없음. 양면은 짧은 면 넘김.

엑셀
대시보드의 기준일을 오늘로 바꿉니다. 주간 시트에서 그 주가 표시됩니다.
가계 시트의 구분에는 수입 또는 지출만 입력합니다.

노션
각 CSV를 새 데이터베이스로 가져옵니다.
주간.csv 가 본편입니다. 할일.csv 의 영역은 일/생활, 상태는 할 일/하는 중/완료 로 맞춥니다.
가계.csv 의 구분은 수입/지출 입니다.

공휴일
2026년 6월 29일 우주항공청 「2027년 월력요항」 기준입니다.
현충일과 신정은 대체공휴일이 없습니다.
노동절과 제헌절은 2026년부터 관공서 공휴일입니다.
"""


def build_zip(pdf_path, xlsx_path, notion_dir):
    zip_path = DIST / "gijun-2027-bundle.zip"
    guide = DIST / "guide.txt"
    guide.write_text(GUIDE, encoding="utf-8")
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.write(pdf_path, "기준-2027/굿노트-PDF.pdf")
        zf.write(xlsx_path, "기준-2027/엑셀.xlsx")
        zf.write(guide, "기준-2027/쓰는법.txt")
        for csv_path in sorted(notion_dir.glob("*.csv")):
            zf.write(csv_path, f"기준-2027/노션/{csv_path.name}")
    return zip_path


def render_previews(pdf_path, page_index):
    PREVIEWS.mkdir(parents=True, exist_ok=True)
    doc = fitz.open(pdf_path)
    wanted = {
        "cover": "cover",
        "contents": "contents",
        "intent": "intent",
        "year": "year",
        "month-2": "month-seollal",
        "month-5": "month-may",
        "week-7": "week",
    }
    # week containing 2027-02-08 (설 연휴 주)
    for key, name in list(wanted.items()):
        if key not in page_index and key.startswith("week"):
            continue
    # Resolve seollal week key from a known date via page map keys already stored.
    matrix = fitz.open(pdf_path)
    assert matrix.page_count == doc.page_count
    matrix.close()

    seollal = date(2027, 2, 8)
    # week-7 is a placeholder; replace using the caller's weeks by filename if present
    names = {
        "cover": page_index["cover"],
        "contents": page_index["contents"],
        "intent": page_index["intent"],
        "year": page_index["year"],
        "month-seollal": page_index["month-2"],
        "month-may": page_index["month-5"],
    }
    # find week page by scanning links is unnecessary; caller passes via page_index keys
    week_key = None
    for key in page_index:
        if key.startswith("week-"):
            week_key = key
            break
    # The seollal week is identified outside; page_index has all week keys.
    # We recompute here.
    start = date(2026, 12, 28)
    n = 1
    d = start
    while d <= date(2027, 12, 31):
        days = [d + timedelta(days=i) for i in range(7)]
        if seollal in days:
            names["week"] = page_index[f"week-{n}"]
            names["week-plain"] = page_index["week-12"]  # a March week, overwritten if missing
            break
        n += 1
        d += timedelta(days=7)
    # March 1 2027 is a Monday: find that week for a clean spread
    march = date(2027, 3, 1)
    d = start
    n = 1
    while d <= date(2027, 12, 31):
        days = [d + timedelta(days=i) for i in range(7)]
        if march in days:
            names["week-march"] = page_index[f"week-{n}"]
            break
        n += 1
        d += timedelta(days=7)
    names["quarter"] = page_index["quarter-1"]

    for name, index in names.items():
        pix = doc[index].get_pixmap(matrix=fitz.Matrix(1.7, 1.7), alpha=False)
        pix.save(PREVIEWS / f"{name}.png")
    doc.close()
    _ = wanted


def check_links(pdf_path, page_index):
    doc = fitz.open(pdf_path)
    errors = []
    for i, page in enumerate(doc):
        for link in page.get_links():
            if link.get("kind") == fitz.LINK_GOTO and "page" not in link:
                errors.append((i, link))
    if errors:
        raise SystemExit(f"broken links: {errors[:5]}")

    def dests(key):
        return {link.get("page") for link in doc[page_index[key]].get_links() if link.get("kind") == fitz.LINK_GOTO}

    assert page_index["contents"] in dests("cover")
    assert page_index["week-6"] in dests("month-2")
    assert page_index["week-7"] in dests("month-2")
    assert page_index["quarter-1"] in dests("month-2")
    assert page_index["month-2"] in dests("week-7")
    assert page_index["year"] in dests("week-7")
    doc.close()


def main():
    assert date(2027, 1, 1).weekday() == 4  # Friday
    assert len(HOLIDAYS) == 24
    sunday_hits = [d for d in HOLIDAYS if d.weekday() == 6]
    assert sunday_hits == [date(2027, 2, 7), date(2027, 6, 6), date(2027, 8, 15), date(2027, 10, 3)]
    weeks = weeks_of_planner()
    assert len(weeks) == 53, len(weeks)
    assert weeks[0]["start"] == date(2026, 12, 28)
    week_by_date = {}
    for week in weeks:
        for d in week["days"]:
            week_by_date[d] = week
    assert week_by_date[date(2027, 1, 1)]["n"] == 1
    assert week_by_date[date(2027, 3, 1)]["days"][0] == date(2027, 3, 1)

    register_fonts()
    pdf_path, page_index = build_pdf(weeks, week_by_date)
    xlsx_path = build_xlsx(weeks)
    notion_dir = build_notion(weeks)
    zip_path = build_zip(pdf_path, xlsx_path, notion_dir)
    check_links(pdf_path, page_index)
    render_previews(pdf_path, page_index)
    from openpyxl import load_workbook

    wb = load_workbook(xlsx_path)
    new_year = wb["달력"]["A2"].value
    if isinstance(new_year, datetime):
        new_year = new_year.date()
    assert new_year == date(2027, 1, 1)
    assert wb["달력"]["C2"].value == "신정"
    assert wb["주간"].max_row == 54
    assert str(wb["대시보드"]["B6"].value).startswith("=SUMIF")
    print(f"pdf {pdf_path.name} {max(page_index.values())+1} pages, {pdf_path.stat().st_size} bytes")
    print(f"xlsx {xlsx_path.name}")
    print(f"zip {zip_path.name}")


if __name__ == "__main__":
    main()
