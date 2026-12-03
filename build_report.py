#!/usr/bin/env python3
"""Сборка PDF-отчёта БРК по файлу Т-баллов.

Читает xlsx со срезами и Т-баллами и строит тот же отчёт, что лежит
в external/cuts_brk.pdf: обложка, оглавление и по странице на каждую
пару «блок шкал × срез». На странице — распределение баллов 0–10
или 1–10, среднее среза и, для частного среза, среднее всей выборки.

Запуск:
    python build_report.py
    python build_report.py --input internal/Т-Баллы_БРК.xlsx --output output/cuts_brk.pdf
"""

from __future__ import annotations

import argparse
import math
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal, ROUND_HALF_EVEN, ROUND_HALF_UP
from pathlib import Path

import openpyxl
from reportlab.lib.colors import Color, white
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

ROOT = Path(__file__).resolve().parent
PAGE_W = 1920
PAGE_H = 1080

# Геометрия страницы снята с эталонного отчёта (координаты сверху вниз).
COL0_X = 56.0
COL_STEP = 54.0
ROW0_Y = 128.0
ROW_STEP = 48.0
MEAN_GAP = 100.0
NAME_GAP = 42.0
BUBBLE_D0 = 34.0
# К 42% кружок уже крупнее, дальше не растёт и не пересекает соседний.
BUBBLE_D_SPAN = 10.0
BUBBLE_FULL_SHARE = 0.42

INK = Color(0x1A / 255, 0x1D / 255, 0x25 / 255)
NAME_COLOR = Color(0x38 / 255, 0x40 / 255, 0x4D / 255)
MUTED = Color(0x6B / 255, 0x74 / 255, 0x82 / 255)
ZERO_TEXT = Color(0x8C / 255, 0x94 / 255, 0xA1 / 255)
COUNT_COLOR = Color(0x6B / 255, 0x74 / 255, 0x82 / 255)
PERCENT_DARK = Color(0x38 / 255, 0x42 / 255, 0x54 / 255)
# Срез — красная, вся выборка — синяя.
LINE_RED = Color(244 / 255, 61 / 255, 54 / 255)
LINE_BLUE = Color(35 / 255, 84 / 255, 214 / 255)
MEAN_LINE_WIDTH = 4.8
MEAN_DOT_RADIUS = 4.8
ZERO_FILL = (0.902, 0.910, 0.925)

MONTHS = (
    "",
    "Январь",
    "Февраль",
    "Март",
    "Апрель",
    "Май",
    "Июнь",
    "Июль",
    "Август",
    "Сентябрь",
    "Октябрь",
    "Ноябрь",
    "Декабрь",
)

FONT_PAIRS = (
    (
        "/Library/Fonts/Segoe UI.ttf",
        "/Library/Fonts/Segoe UI Bold.ttf",
    ),
    (
        "C:/Windows/Fonts/segoeui.ttf",
        "C:/Windows/Fonts/segoeuib.ttf",
    ),
    (
        "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
    ),
    (
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    ),
    (
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
    ),
)


@dataclass(frozen=True)
class Slice:
    title: str
    # Столбец A–G: в группу попадают только строки с 1 в этом столбце.
    flag: str | None = None
    # Общая выборка БРК: все участники, без фильтра.
    base: bool = False


@dataclass(frozen=True)
class Block:
    name: str
    score_min: int
    score_max: int
    scales: tuple[str, ...]
    # Имя вычисляемой шкалы. Считается по `scales`, в файл её нет.
    composite: str | None = None
    # Цвет пузыря: бледный и насыщенный (R, R, G, G, B, B). Ноль остаётся серым.
    gradient: tuple[float, float, float, float, float, float] = (
        0.8824, 105 / 255,
        0.9286, 164 / 255,
        0.9694, 216 / 255,
    )


@dataclass
class ScaleStats:
    name: str
    counts: list[int]
    n: int
    total: Decimal
    divisor: int

    @property
    def raw_mean(self) -> float | None:
        if self.n == 0:
            return None
        return float(self.total / Decimal(self.divisor))

    @property
    def displayed_mean(self) -> Decimal | None:
        if self.n == 0:
            return None
        # Как в эталоне: ровно 0.005 округляется к чётному знаку.
        return (self.total / Decimal(self.divisor)).quantize(
            Decimal("0.01"), rounding=ROUND_HALF_EVEN
        )

    @property
    def label(self) -> str:
        mean = self.displayed_mean
        if mean is None:
            return "—"
        return f"{mean:.2f}"


BLOCKS: tuple[Block, ...] = (
    Block(
        "Черты личности",
        1,
        10,
        (
            "Эмоциональная устойчивость (С)",
            "Тревожность (O)",
            "Внутреннее напряжение (Q4)",
            "Импульсивность (F)",
            "Дипломатичность (N)",
            "Восприятие (I)",
            "Открытость (A)",
            "Концептуальность (M)",
            "Автономность (Q2)",
            "Ответственность (G)",
            "Самоконтроль (Q3)",
            "Критичность (Q1)",
            "Осторожность (L)",
            "Смелость (H)",
            "Лидерство (E)",
        ),
        gradient=(0.8824, 105 / 255, 0.9286, 164 / 255, 0.9694, 216 / 255),
    ),
    Block(
        "Ценности",
        0,
        10,
        (
            "Причастность",
            "Традицонализм",
            "Жажда впечатлений",
            "Эстетичность",
            "Гедонизм",
            "Признание",
            "Достижения",
            "Коммерческий подход",
            "Безопасность",
            "Интеллект",
        ),
        gradient=(0.9898, 242 / 255, 0.9631, 208 / 255, 0.8267, 34 / 255),
    ),
    Block(
        "Поведение в стрессе",
        0,
        10,
        (
            "Самообладание и самоутверждение",
            "Контроль над ситуацией",
            "Позитивная мотивация и снижение стресса",
            "Замещение, отвлечение, бегство от стресса",
            "Антиципирующее избегание",
            "Поиск социальной поддержки",
            "Самообвинение и жалость к себе",
            "Социальная замкнутость",
            "Заезженная пластинка",
            "Самооправдание",
            "Агрессия",
        ),
        gradient=(0.9075, 137 / 255, 0.9537, 196 / 255, 0.8541, 69 / 255),
    ),
    Block(
        "Выгорание",
        0,
        10,
        (
            "Фаза 1. Напряжение. Усталость от нагрузки, скорости и принципов работы",
            "Фаза 1. Напряжение. Профессиональный тупик",
            "Фаза 2. Сопротивление. Усталость от коммуникаций",
            "Фаза 2. Сопротивление. Уход от коммуникаций",
            "Фаза 3. Истощение. Сокращение внимания",
            "Фаза 3. Истощение. Психосоматика",
        ),
        composite="Общий уровень выгорания",
        gradient=(1.0, 255 / 255, 0.9200, 153 / 255, 0.8400, 51 / 255),
    ),
)

SLICES: tuple[Slice, ...] = (
    Slice("БРК", base=True),
    Slice("РУКОВОДИТЕЛИ", flag="Рук-ли"),
    Slice("11 ЭТАЖ", flag="11 этаж"),
    Slice("9 ЭТАЖ", flag="9 этаж"),
    Slice("8 ЭТАЖ", flag="8 этаж"),
    Slice("6 ЭТАЖ", flag="6 этаж"),
    Slice("6 ЭТАЖ НЕ ДКО", flag="6 этаж не ДКО"),
)


def register_fonts() -> tuple[str, str]:
    for regular, bold in FONT_PAIRS:
        if Path(regular).exists() and Path(bold).exists():
            pdfmetrics.registerFont(TTFont("Report", regular))
            pdfmetrics.registerFont(TTFont("Report-Bold", bold))
            return "Report", "Report-Bold"
    raise SystemExit(
        "Не найден шрифт с кириллицей. Нужен Segoe UI, Arial, DejaVu или Liberation Sans."
    )


def load_rows(path: Path) -> list[dict]:
    workbook = openpyxl.load_workbook(path, data_only=True)
    sheet = workbook.active
    table = list(sheet.iter_rows(values_only=True))
    if not table:
        raise SystemExit(f"В файле {path} нет строк.")
    header = ["" if cell is None else str(cell).strip() for cell in table[0]]
    rows = []
    for raw in table[1:]:
        if raw is None or all(cell is None for cell in raw):
            continue
        rows.append({header[i]: raw[i] for i in range(len(header)) if header[i]})
    if not rows:
        raise SystemExit(f"В файле {path} нет данных.")
    return rows


def require_columns(rows: list[dict]) -> None:
    present = set(rows[0])
    missing = []
    for block in BLOCKS:
        for scale in block.scales:
            if scale not in present:
                missing.append(scale)
    for sl in SLICES:
        if sl.flag and sl.flag not in present:
            missing.append(sl.flag)
    if missing:
        joined = ", ".join(missing)
        raise SystemExit(f"В файле нет колонок: {joined}")


def is_marked(value) -> bool:
    return value == 1 or value == 1.0


def select_rows(rows: list[dict], sl: Slice) -> list[dict]:
    if sl.base:
        return list(rows)
    if sl.flag:
        return [row for row in rows if is_marked(row.get(sl.flag))]
    return []


def as_decimal(value) -> Decimal | None:
    if isinstance(value, bool) or value is None or value == "":
        return None
    if isinstance(value, (int, float, Decimal)):
        return Decimal(str(value))
    return None


def histogram(values: list[Decimal], score_min: int, score_max: int) -> list[int]:
    counts = [0] * (score_max - score_min + 1)
    for value in values:
        bucket = int(value.to_integral_value(rounding=ROUND_HALF_UP))
        bucket = min(score_max, max(score_min, bucket))
        counts[bucket - score_min] += 1
    return counts


def scale_stats(rows: list[dict], name: str, block: Block) -> ScaleStats:
    values = []
    for row in rows:
        number = as_decimal(row.get(name))
        if number is not None:
            values.append(number)
    total = sum(values, Decimal(0))
    return ScaleStats(
        name=name,
        counts=histogram(values, block.score_min, block.score_max),
        n=len(values),
        total=total,
        divisor=len(values),
    )


def composite_stats(rows: list[dict], block: Block) -> ScaleStats:
    """Общий уровень — среднее шести фаз.

    На графике балл человека округляется до целого (половинки — к чётному,
    как в эталонном отчёте). Подпись среднего считается по неокруглённым
    средним.
    """
    person_means: list[Decimal] = []
    rounded: list[Decimal] = []
    phase_total = Decimal(0)
    for row in rows:
        phases = [as_decimal(row.get(name)) for name in block.scales]
        if any(value is None for value in phases):
            continue
        total = sum(phases, Decimal(0))
        person_means.append(total / Decimal(len(phases)))
        phase_total += total
        rounded.append(Decimal(round(float(total / Decimal(len(phases))))))
    n = len(person_means)
    return ScaleStats(
        name=block.composite or "Общий уровень выгорания",
        counts=histogram(rounded, block.score_min, block.score_max),
        n=n,
        total=phase_total,
        divisor=len(block.scales) * n,
    )


def block_stats(rows: list[dict], block: Block) -> list[ScaleStats]:
    stats = [scale_stats(rows, name, block) for name in block.scales]
    if block.composite:
        stats.append(composite_stats(rows, block))
    return stats


def slice_label(sl: Slice) -> str:
    """В заголовке только срез, без названия блока и без «ОТЧЁТ БРК»."""
    if sl.base:
        return "БРК"
    return sl.title


def heading(block: Block, sl: Slice, number: int) -> str:
    return f"{number}. {block.name}: {slice_label(sl)}"


def toc_heading(block: Block, sl: Slice) -> str:
    return f"{block.name}: {slice_label(sl)}"


def column_x(score: int, score_min: int) -> float:
    return COL0_X + (score - score_min) * COL_STEP


def mean_x(raw_mean: float, score_min: int) -> float:
    return column_x(score_min, score_min) + (raw_mean - score_min) * COL_STEP


def bubble_diameter(share: float) -> float:
    if share <= 0:
        return BUBBLE_D0
    amount = min(1.0, share / BUBBLE_FULL_SHARE)
    return BUBBLE_D0 + BUBBLE_D_SPAN * amount


def bubble_fill(share: float, block: Block) -> Color:
    if share <= 0:
        return Color(*ZERO_FILL)
    # Полная насыщенность уже к ~36%: выше доли на графиках почти не бывают.
    amount = min(1.0, share / 0.36) ** 0.65
    pale_r, rich_r, pale_g, rich_g, pale_b, rich_b = block.gradient
    channels = (
        pale_r + (rich_r - pale_r) * amount,
        pale_g + (rich_g - pale_g) * amount,
        pale_b + (rich_b - pale_b) * amount,
    )
    return Color(*(max(0.0, min(1.0, channel)) for channel in channels))


def _luminance(color: Color) -> float:
    def channel(value: float) -> float:
        if value <= 0.04045:
            return value / 12.92
        return ((value + 0.055) / 1.055) ** 2.4

    return 0.2126 * channel(color.red) + 0.7152 * channel(color.green) + 0.0722 * channel(color.blue)


def percent_color(percent: int, fill: Color) -> Color:
    if percent <= 0:
        return ZERO_TEXT
    # Белый текст только на уже насыщенной тёмной заливке.
    if _luminance(fill) <= 0.22:
        return white
    return PERCENT_DARK


def percent_value(count: int, total: int) -> int:
    if total <= 0:
        return 0
    # Ровно .5% округляется к чётному, как подписи среднего.
    return int(
        (Decimal(count) * 100 / Decimal(total)).quantize(
            Decimal("1"), rounding=ROUND_HALF_EVEN
        )
    )


def font_metrics(font: str, size: float) -> tuple[float, float]:
    face = pdfmetrics.getFont(font).face
    return face.ascent * size / 1000, face.descent * size / 1000


def draw_at_top(c: canvas.Canvas, font: str, size: float, x: float, top: float, text: str, align: str = "left") -> None:
    ascent, _descent = font_metrics(font, size)
    baseline = PAGE_H - (top + ascent)
    c.setFont(font, size)
    if align == "right":
        c.drawRightString(x, baseline, text)
    elif align == "center":
        c.drawCentredString(x, baseline, text)
    else:
        c.drawString(x, baseline, text)


DEVIATION_MARK = Decimal("0.5")


def append_smooth_curve(path, points: list[tuple[float, float]]) -> None:
    """Кривая Катмулла–Рома: проходит через все точки без изломов."""
    path.moveTo(*points[0])
    count = len(points)
    for index in range(count - 1):
        before = points[index - 1] if index else points[index]
        start = points[index]
        end = points[index + 1]
        after = points[index + 2] if index + 2 < count else points[index + 1]
        path.curveTo(
            start[0] + (end[0] - before[0]) / 6,
            start[1] + (end[1] - before[1]) / 6,
            end[0] - (after[0] - start[0]) / 6,
            end[1] - (after[1] - start[1]) / 6,
            end[0],
            end[1],
        )


def draw_deviation_arrow(c: canvas.Canvas, x_left: float, center_from_top: float, upward: bool) -> None:
    """Тонкая стрелка справа от среднего: вверх или вниз."""
    width = 8.0
    height = 13.0
    cx = x_left + width / 2
    cy = PAGE_H - center_from_top
    c.setStrokeColor(INK)
    c.setLineWidth(1.05)
    c.setLineCap(1)
    c.setLineJoin(1)
    path = c.beginPath()
    if upward:
        tip = cy + height / 2
        path.moveTo(cx, cy - height / 2)
        path.lineTo(cx, tip)
        path.moveTo(cx - width / 2, tip - 4.5)
        path.lineTo(cx, tip)
        path.lineTo(cx + width / 2, tip - 4.5)
    else:
        tip = cy - height / 2
        path.moveTo(cx, cy + height / 2)
        path.lineTo(cx, tip)
        path.moveTo(cx - width / 2, tip + 4.5)
        path.lineTo(cx, tip)
        path.lineTo(cx + width / 2, tip + 4.5)
    c.drawPath(path, stroke=1, fill=0)


def draw_centered(c: canvas.Canvas, font: str, size: float, x: float, center_from_top: float, text: str) -> None:
    ascent, descent = font_metrics(font, size)
    baseline = PAGE_H - (center_from_top + (ascent + descent) / 2)
    c.setFont(font, size)
    c.drawCentredString(x, baseline, text)


def latest_period(rows: list[dict]) -> str | None:
    latest = None
    for row in rows:
        raw = row.get("Окончание заполнения")
        if isinstance(raw, datetime):
            moment = raw
        elif isinstance(raw, str) and raw.strip():
            try:
                moment = datetime.strptime(raw.strip(), "%d.%m.%Y %H:%M:%S")
            except ValueError:
                continue
        else:
            continue
        if latest is None or moment > latest:
            latest = moment
    if latest is None:
        return None
    return f"{MONTHS[latest.month]} {latest.year}"


def draw_cover(c: canvas.Canvas, font: str, period: str | None, sample_size: int, pages: int) -> None:
    c.setFillColor(INK)
    draw_at_top(
        c, font, 26, PAGE_W / 2, 408, "ВИЗУАЛИЗАЦИЯ РЕЗУЛЬТАТОВ ОЦЕНКИ", "center"
    )
    draw_at_top(c, font, 22, PAGE_W / 2, 482, "Отчёт БРК", "center")

    bits = []
    if period:
        bits.append(period)
    bits.append(f"n = {sample_size}")
    bits.append(f"{pages} распределений")
    c.setFillColor(MUTED)
    draw_at_top(c, font, 13, PAGE_W / 2, 849, "  ·  ".join(bits), "center")
    c.showPage()


def draw_toc(c: canvas.Canvas, font: str, bold: str, entries: list[tuple[str, int]]) -> None:
    per_page = 16
    for offset in range(0, len(entries), per_page):
        chunk = entries[offset : offset + per_page]
        c.setFillColor(INK)
        draw_at_top(c, font, 22, 78, 60, "ОГЛАВЛЕНИЕ")
        for index, (title, page_number) in enumerate(chunk):
            top = 140 + index * 52
            number = offset + index + 1
            c.setFillColor(INK)
            draw_at_top(c, font, 13, 78, top, f"{number}.  {title}")
            draw_at_top(c, bold, 13, 1842, top, str(page_number), "right")
            link_bottom = PAGE_H - (top + 22)
            c.linkAbsolute(
                "",
                f"dist-{page_number}",
                (70, link_bottom, 1860, link_bottom + 28),
            )
        c.showPage()


def draw_distribution(
    c: canvas.Canvas,
    font: str,
    bold: str,
    title: str,
    block: Block,
    stats: list[ScaleStats],
    reference: list[ScaleStats] | None,
    page_number: int,
) -> None:
    c.bookmarkPage(f"dist-{page_number}")
    c.setFillColor(INK)
    draw_at_top(c, font, 20, 64, 37, title)

    if not stats or stats[0].n == 0:
        c.setFillColor(MUTED)
        draw_at_top(c, font, 16, 64, 120, "Нет наблюдений в этом срезе.")
        c.showPage()
        return

    score_min = block.score_min
    score_max = block.score_max
    scores = list(range(score_min, score_max + 1))
    last_row = ROW0_Y + (len(stats) - 1) * ROW_STEP
    mean_right = column_x(score_max, score_min) + MEAN_GAP
    name_x = mean_right + NAME_GAP

    for row_index, scale in enumerate(stats):
        center_y = ROW0_Y + row_index * ROW_STEP
        for score, count in zip(scores, scale.counts):
            share = count / scale.n if scale.n else 0
            diameter = bubble_diameter(share)
            radius = diameter / 2
            cx = column_x(score, score_min)
            cy = PAGE_H - center_y
            c.setStrokeColor(white)
            c.setLineWidth(1.3)
            c.setFillColor(bubble_fill(share, block))
            c.circle(cx, cy, radius, stroke=1, fill=1)

    def row_extent(row_index: int) -> float:
        """Внешний край ряда: один и тот же для обеих линий."""
        scale = stats[row_index]
        if not scale.n:
            return BUBBLE_D0 / 2
        return max(bubble_diameter(count / scale.n) for count in scale.counts) / 2

    top_extent = row_extent(0)
    bottom_extent = row_extent(len(stats) - 1)
    y_first = PAGE_H - ROW0_Y
    y_last = PAGE_H - last_row

    def stroke_means(series: list[ScaleStats], color: Color) -> None:
        points = []
        for row_index, scale in enumerate(series):
            if scale.raw_mean is None:
                continue
            points.append(
                (
                    mean_x(scale.raw_mean, score_min),
                    PAGE_H - (ROW0_Y + row_index * ROW_STEP),
                )
            )
        if len(points) < 2:
            return
        # Обе линии начинаются и заканчиваются на одном уровне — по краю диаграммы.
        points.insert(0, (points[0][0], y_first + top_extent))
        points.append((points[-1][0], y_last - bottom_extent))
        c.setLineCap(1)
        c.setLineJoin(1)
        path = c.beginPath()
        append_smooth_curve(path, points)
        c.setStrokeColor(color)
        c.setFillColor(color)
        c.setLineWidth(MEAN_LINE_WIDTH)
        c.drawPath(path, stroke=1, fill=0)
        for x, y in (points[0], points[-1]):
            c.circle(x, y, MEAN_DOT_RADIUS, stroke=0, fill=1)

    if reference is not None:
        stroke_means(reference, LINE_BLUE)
    stroke_means(stats, LINE_RED)

    for row_index, scale in enumerate(stats):
        center_y = ROW0_Y + row_index * ROW_STEP
        for score, count in zip(scores, scale.counts):
            share = count / scale.n if scale.n else 0
            radius = bubble_diameter(share) / 2
            cx = column_x(score, score_min)
            percent = percent_value(count, scale.n)
            c.setFillColor(percent_color(percent, bubble_fill(share, block)))
            draw_centered(c, bold, 15, cx, center_y, f"{percent}%")
            if count:
                # Число стоит в зазоре справа снизу от пузыря, не на заливке.
                c.setFillColor(COUNT_COLOR)
                c.setFont(bold, 11)
                c.drawString(
                    cx + radius + 2.5,
                    PAGE_H - (center_y + radius),
                    str(count),
                )

        c.setFillColor(INK)
        mean_ascent, mean_descent = font_metrics(bold, 22)
        c.setFont(bold, 22)
        c.drawRightString(
            mean_right,
            PAGE_H - (center_y + (mean_ascent + mean_descent) / 2),
            scale.label,
        )
        if reference is not None:
            base = reference[row_index]
            if scale.displayed_mean is not None and base.displayed_mean is not None:
                gap = scale.displayed_mean - base.displayed_mean
                if gap >= DEVIATION_MARK:
                    draw_deviation_arrow(c, mean_right + 10, center_y, upward=True)
                elif gap <= -DEVIATION_MARK:
                    draw_deviation_arrow(c, mean_right + 10, center_y, upward=False)
        name_ascent, name_descent = font_metrics(bold, 17)
        c.setFillColor(NAME_COLOR)
        c.setFont(bold, 17)
        c.drawString(
            name_x,
            PAGE_H - (center_y + (name_ascent + name_descent) / 2),
            scale.name,
        )

    c.setFillColor(MUTED)
    for score in scores:
        x = column_x(score, score_min)
        draw_centered(c, bold, 14, x, ROW0_Y - 42, str(score))
        draw_centered(c, bold, 14, x, last_row + 42, str(score))

    if reference is not None:
        c.setFillColor(MUTED)
        draw_at_top(
            c,
            font,
            10,
            PAGE_W - 48,
            1054,
            "Красная линия — среднее этого среза, синяя — среднее всей выборки БРК. Стрелка — отклонение от выборки на 0,5 и больше.",
            "right",
        )
    c.showPage()


def build(input_path: Path, output_path: Path) -> None:
    font, bold = register_fonts()
    rows = load_rows(input_path)
    require_columns(rows)

    base_slice = next(sl for sl in SLICES if sl.base)
    base_rows = select_rows(rows, base_slice)
    groups = [(sl, select_rows(rows, sl)) for sl in SLICES]

    pages = []
    number = 1
    for block in BLOCKS:
        reference = block_stats(base_rows, block)
        for sl, chosen in groups:
            stats = reference if sl.base else block_stats(chosen, block)
            pages.append((number, block, sl, stats, None if sl.base else reference))
            number += 1

    toc_pages = (len(pages) + 15) // 16
    first_chart = 2 + toc_pages
    output_path.parent.mkdir(parents=True, exist_ok=True)

    c = canvas.Canvas(str(output_path), pagesize=(PAGE_W, PAGE_H))
    c.setTitle("Визуализация результатов оценки. Отчёт БРК")
    period = latest_period(base_rows or rows)
    draw_cover(c, font, period, len(base_rows), len(pages))
    draw_toc(
        c,
        font,
        bold,
        [
            (toc_heading(block, sl), first_chart + index)
            for index, (_number, block, sl, _stats, _reference) in enumerate(pages)
        ],
    )
    for index, (number, block, sl, stats, reference) in enumerate(pages):
        draw_distribution(
            c,
            font,
            bold,
            heading(block, sl, number),
            block,
            stats,
            reference,
            first_chart + index,
        )
    c.save()
    print(f"Готово: {output_path}")
    print(f"Страниц: {1 + toc_pages + len(pages)}, выборка n = {len(base_rows)}, распределений: {len(pages)}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Собрать PDF-отчёт БРК из xlsx с Т-баллами.")
    parser.add_argument(
        "--input",
        type=Path,
        default=ROOT / "internal" / "Т-Баллы_БРК.xlsx",
        help="Файл Т-баллов (по умолчанию internal/Т-Баллы_БРК.xlsx)",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=ROOT / "output" / "cuts_brk.pdf",
        help="Куда сохранить PDF (по умолчанию output/cuts_brk.pdf)",
    )
    args = parser.parse_args()
    if not args.input.exists():
        raise SystemExit(f"Нет файла: {args.input}")
    build(args.input, args.output)


if __name__ == "__main__":
    main()
