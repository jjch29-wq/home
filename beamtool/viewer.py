"""Interactive cross-section sketch and BeamTool 8 settings viewer."""

import csv
from dataclasses import asdict, dataclass, replace
from functools import cached_property
import json
from math import asin, atan2, ceil, cos, degrees, floor, hypot, isclose, isfinite, log10, pi, radians, sin, tan
from pathlib import Path
from tempfile import NamedTemporaryFile
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
import webbrowser
from xml.etree import ElementTree
from uuid import uuid4

from inspect_project import read_workspace
from review_report import INSTRUMENT_FIELDS, REPORT_FIELDS, REPORT_LANGUAGES, render_review_sheet, section_svg


TRANSDUCER_COLUMNS = ("Manufacturer", "PartNo", "Frequency", "TotalElements", "ElementPitch",
                      "ElementWidth", "ElementPassiveWidth")
TRANSDUCER_FIELDS = dict(zip(TRANSDUCER_COLUMNS[1:], ("transducer_part", "frequency", "elements",
                                                      "pitch", "element_width", "passive_width")))
OLYMPUS_PROBES = {
    "5L64-A2": (5.0, 64, .60, 10.0), "5L16-A1": (5.0, 16, .60, 10.0),
    "3.5L16-A3": (3.5, 16, 1.60, 16.0), "5L16-A3": (5.0, 16, 1.20, 12.0),
    "1.5L16-A4": (1.5, 16, 2.80, 26.0), "2.25L16-A4": (2.25, 16, 2.00, 20.0),
    "2.25L32-A5": (2.25, 32, .75, 24.0), "5L32-A5": (5.0, 32, .60, 20.0),
    "5L32-A11": (5.0, 32, .60, 10.0), "5L64-A12": (5.0, 64, .60, 10.0),
    "5L16-A10": (5.0, 16, .60, 10.0), "10L32-A10": (10.0, 32, .31, 7.0),
    "5CCEV35-A15": (5.0, 16, .50, 10.0), "7.5CCEV35-A15": (7.5, 16, .50, 10.0),
    "10CCEV35-A15": (10.0, 32, .25, 7.0),
}
WEDGE_DIMENSIONS = {
    "SA2-N55S": (69.0, 43.0, 30.0), "SA1-N60S": (30.0, 16.0, 30.0),
    "SA3-N45S": (55.0, 30.0, 37.0), "SA3-N60S": (58.0, 32.0, 37.0),
    "SA4-N45S": (90.0, 51.0, 47.0), "SA4-N60S": (86.0, 45.0, 47.0),
    "SA5-N45S": (57.0, 37.0, 47.0), "SA5-N60S": (46.0, 25.0, 43.0),
    "SA11-N55S": (41.0, 29.0, 23.0), "SA12-N55S": (73.0, 45.0, 23.0),
    "SA10-N55S": (23.0, 14.0, 23.0), "SA15-N60S": (18.0, 12.0, 22.0),
}
PROBE_WEDGE_PRESETS = {
    f"Olympus {probe} + {wedge}": (probe, wedge)
    for probe in OLYMPUS_PROBES for wedge in WEDGE_DIMENSIONS
    if probe.rsplit("-", 1)[-1] == wedge.split("-", 1)[0][1:]
}
WEDGE_FRONT = 9.0
PROJECT_FILE_TYPES = (("초음파 작업대 프로젝트", "*.utwork.json"), ("JSON", "*.json"))
INSTRUMENT_PRESETS = (
    "OMNISCAN_X3(64:128PR) PAUT (QC-0093084)",
    "PAUT MX2 (OMNI2-103085)",
    "OmniScan-MX2 PAUT (OMNI2-100055)",
)
PROBE_KINDS = ("PA", "듀얼 PA", "TOFD", "일반 UT")
DRAW_TOOLS = ("선택", "화면 이동", "선", "사각형", "원", "문자", "거리 치수", "시험체 외곽선")
HARDWARE_DEFAULTS = {"transducer_part": "", "frequency": 5.0, "elements": 64, "pitch": 0.6,
                     "element_width": 0.5, "passive_width": 10.0, "instrument": 1, "channel": 1,
                     "wedge_part": "", "velocity": 2.4, "wedge_width": 20.0, "angle": 36.0,
                     "wedge_length": 54.0, "wedge_height": 32.0, "reverse_elements": False,
                     "show_wedge": True, "use_element_origin": False,
                     "wedge_x": 58.6, "wedge_xt": 10.0, "wedge_z": 11.0}


def probe_family(part):
    return part.rsplit("-", 1)[-1] if part in OLYMPUS_PROBES else ""


@dataclass(frozen=True)
class WedgeProfile:
    length: float = 54.0
    height: float = 32.0
    angle: float = 36.0
    first_element_x: float | None = None
    first_element_z: float | None = None

    @property
    def rear(self):
        return WEDGE_FRONT - self.length

    def ramp(self):
        if self.first_element_x is not None:
            u0, y0 = self.element_point(0, 0)
            gradient = tan(radians(self.angle))
            low = max(self.rear, min(u0, u0 + (y0 + 3) / gradient))
            high = min(WEDGE_FRONT, u0 + (y0 + self.height) / gradient)
            return (low, y0 - (low - u0) * gradient), (high, y0 - (high - u0) * gradient)
        shoulder = WEDGE_FRONT - min(8, self.length / 5)
        low = min(3, self.height / 5)
        rise = self.height - low
        run = min(shoulder - self.rear, rise / max(.01, tan(radians(self.angle))))
        return (shoulder - run, -low), (shoulder, -self.height)

    def outline(self):
        start, end = self.ramp()
        return ((self.rear, 0), (WEDGE_FRONT, 0), (WEDGE_FRONT, -self.height), end,
                start, (self.rear, start[1]))

    def element_point(self, index, pitch):
        angle = radians(self.angle)
        distance = index * pitch
        return WEDGE_FRONT - self.first_element_x + distance * cos(angle), -self.first_element_z - distance * sin(angle)

    def transducer_point(self, fraction, pitch=0.6, count=64):
        if self.first_element_x is not None:
            return self.element_point(fraction * (count - 1), pitch)
        (u0, y0), (u1, y1) = self.ramp()
        t = .12 + .76 * fraction
        return u0 + (u1 - u0) * t, y0 + (y1 - y0) * t

    def transducer_outline(self, pitch=0.6, count=64):
        (u0, y0), (u1, y1) = self.transducer_point(0, pitch, count), self.transducer_point(1, pitch, count)
        if count == 1 and self.first_element_x is not None:
            angle = radians(self.angle)
            u0, y0 = u0 - pitch * cos(angle) / 2, y0 + pitch * sin(angle) / 2
            u1, y1 = u1 + pitch * cos(angle) / 2, y1 - pitch * sin(angle) / 2
        length = hypot(u1 - u0, y1 - y0)
        dx, dy = 3 * (y1 - y0) / length, -3 * (u1 - u0) / length
        return ((u0, y0), (u0 + dx, y0 + dy), (u1 + dx, y1 + dy), (u1, y1))


def wedge_profile(hardware):
    if hardware["use_element_origin"]:
        return WedgeProfile(hardware["wedge_x"] + hardware["wedge_xt"], hardware["wedge_height"],
                            hardware["angle"], hardware["wedge_x"], hardware["wedge_z"])
    return WedgeProfile(hardware["wedge_length"], hardware["wedge_height"], hardware["angle"])


def valid_element_origin(hardware):
    if not hardware["use_element_origin"]:
        return True
    x, xt, z = (hardware[key] for key in ("wedge_x", "wedge_xt", "wedge_z"))
    if not (0 < x <= 1000 and 0 <= xt <= 1000 and 5 <= x + xt <= 1000
            and 0 < z < hardware["wedge_height"] and 0 < hardware["angle"] < 90):
        return False
    profile = wedge_profile(hardware)
    u, depth = profile.element_point(hardware["elements"] - 1, hardware["pitch"])
    return u <= WEDGE_FRONT and -depth <= hardware["wedge_height"]
ZETEC_PRESETS = (
    ("AL - 3.5 MHz", 3.5, 32, .6, .5, 15), ("AL - 5 MHz", 5, 32, .6, .5, 15),
    ("AM - 10 MHz", 10, 32, .31, .21, 10), ("AM - 2.25 MHz", 2.25, 16, .75, .65, 12),
    ("AM - 3.5 MHz", 3.5, 16, .6, .5, 10), ("AM - 5 MHz", 5, 16, .6, .5, 10),
    ("AS - 10 MHz", 10, 16, .31, .21, 5), ("AS - 5 MHz", 5, 12, .6, .5, 7.2),
    ("AS - 7.5 MHz", 7.5, 12, .6, .5, 10),
    ("AXL - 1.5 MHz", 1.5, 32, 1, .9, 20), ("AXL - 2.25 MHz", 2.25, 32, 1, .9, 20),
    ("LL - 10 MHz", 10, 128, .75, .65, 10), ("LL - 2.25 MHz", 2.25, 128, .75, .65, 10),
    ("LL - 3.5 MHz", 3.5, 128, .75, .65, 10), ("LL - 5 MHz", 5, 128, .75, .65, 10),
    ("LM - 10 MHz", 10, 64, .6, .5, 10), ("LM - 2.25 MHz", 2.25, 64, .6, .5, 12),
    ("LM - 3.5 MHz", 3.5, 64, .6, .5, 10), ("LM - 5 MHz", 5, 64, .6, .5, 10),
)


@dataclass(frozen=True)
class Beamset:
    start: float = 35
    stop: float = 70
    step: float = 1
    first_element: int = 1
    aperture: int = 32
    entry_offset: float = -7
    use_refraction: bool = True
    reverse_elements: bool | None = None

    def angles(self):
        count = floor((self.stop - self.start) / self.step + 1e-9) + 1
        return [self.start + index * self.step for index in range(count)]


def cap_vertices(half_span, depth, height, incline):
    return [(x, -incline * max(x, 0) + depth + height * (1 - (x / half_span) ** 2))
            for x in (half_span * step / 12 for step in range(-12, 13))]


def t_joint_caps(faces, outer_height, root_height, fill_boundary=False):
    """Return schematic reinforcement contours for a right-facing bevel over a flat plate."""
    plates = []
    bevels = []
    for face in faces:
        xs, ys = zip(*face)
        left, right, top, bottom = min(xs), max(xs), min(ys), max(ys)
        if right - left > bottom - top and {(left, top), (right, top), (left, bottom), (right, bottom)} <= set(face):
            plates.append((left, right, top, bottom))
        if bottom - top <= right - left:
            continue
        for a, b in zip(face, (*face[1:], face[0])):
            low, high = sorted((a, b), key=lambda point: -point[1])
            if low[1] > high[1] and high[0] > low[0] and isclose(low[1], bottom, abs_tol=1e-7):
                bevels.append((low, high))
    candidates = []
    for (x, y), (upper_x, upper_y) in bevels:
        for left, right, top, bottom in plates:
            gap = top - y
            if left <= x <= right and upper_x < right and -1e-7 <= gap <= max(10, bottom - top):
                candidates.append((abs(gap), x, y, upper_x, upper_y, left, right, top))
    if not candidates:
        return ()
    _, x, root_y, upper_x, upper_y, left, right, top = min(candidates)
    shapes = []
    reach = max(3.0, (upper_x - x) / 2)
    toe = min(right, upper_x + reach)
    outer = [(upper_x + (toe - upper_x) * t + outer_height * sin(pi * t),
              upper_y + (top - upper_y) * t - outer_height * sin(pi * t))
             for t in (index / 20 for index in range(21))]
    toe_x = max(left, x - reach / 2)
    root = [(x + (toe_x - x) * t - 4 * root_height * t * (1 - t),
             root_y + (top - root_y) * t)
            for t in (index / 20 for index in range(21))]
    if fill_boundary:
        return (*outer, *reversed(root))
    if outer_height:
        shapes.append(("외곽 덧살", outer))
    if root_height:
        shapes.append(("루트 덧살", root))
    return shapes


def polygon_contains(polygon, x, y):
    inside = False
    for (ax, ay), (bx, by) in zip(polygon, (*polygon[1:], polygon[0])):
        if (ay > y) != (by > y) and x < ax + (bx - ax) * (y - ay) / (by - ay):
            inside = not inside
    return inside


def joined_beam_path(entry, next_point, members, plate_bottom):
    """Follow the ray in the union of connected same-material members."""
    dx, dy = next_point[0] - entry[0], next_point[1] - entry[1]
    length = hypot(dx, dy)
    if length <= 1e-9:
        return [entry]
    dx, dy = dx / length, dy / length
    path = [entry]
    for _ in range(6):
        x, y = path[-1]
        intersections = []
        for member in members:
            for (ax, ay), (bx, by) in zip(member, (*member[1:], member[0])):
                sx, sy = bx - ax, by - ay
                cross = dx * sy - dy * sx
                if abs(cross) < 1e-9:
                    continue
                distance = ((ax - x) * sy - (ay - y) * sx) / cross
                fraction = ((ax - x) * dy - (ay - y) * dx) / cross
                if distance > 1e-6 and -1e-8 <= fraction <= 1 + 1e-8:
                    intersections.append((distance, sx, sy))
        for distance, sx, sy in sorted(intersections):
            px, py = x + distance * dx, y + distance * dy
            if any(polygon_contains(member, px + 1e-5 * dx, py + 1e-5 * dy) for member in members):
                continue
            path.append((px, py))
            if abs(py - plate_bottom) < 1e-6:
                return path
            nx, ny = -sy, sx
            projection = (dx * nx + dy * ny) / (nx * nx + ny * ny)
            dx, dy = dx - 2 * projection * nx, dy - 2 * projection * ny
            break
        else:
            break
    return path


@dataclass(frozen=True)
class PlateOutline:
    top: tuple
    bottom: tuple
    butt_gap: float | None = None
    butt_edge: str = "right"
    manual_outer: tuple = ()
    manual_root: tuple = ()

    @cached_property
    def maximum_thickness(self):
        stations = {x for x, _ in (*self.top, *self.bottom)}
        return max(self.height(self.bottom, x) - self.height(self.top, x) for x in stations)

    def members(self):
        if self.butt_gap is None:
            return (self,)
        right_edge = self.butt_edge == "right"
        sign = 1 if right_edge else -1
        tip = self.top[-1 if right_edge else 0][0]

        def translate(chain):
            return tuple(sorted((sign * (x - tip) - self.butt_gap / 2, y) for x, y in chain))

        def reflect(chain):
            return tuple((-x, y) for x, y in reversed(chain))

        top, bottom = translate(self.top), translate(self.bottom)
        return PlateOutline(top, bottom), PlateOutline(reflect(top), reflect(bottom))

    def with_butt_thickness(self, thickness):
        if self.butt_gap is None or self.manual_outer or self.manual_root:
            raise ValueError("자동 덧살을 사용하는 맞대기 단면에서 두께를 변경할 수 있습니다.")
        delta = thickness - self.maximum_thickness
        sign = 1 if self.butt_edge == "right" else -1

        def orient(chain):
            return tuple(sorted((sign * x, y) for x, y in chain))

        top, bottom = orient(self.top), orient(self.bottom)
        if any(not isclose(y, bottom[0][1], abs_tol=1e-8) for _, y in bottom):
            raise ValueError("아랫면이 수평인 맞대기 단면에서 두께를 변경할 수 있습니다.")
        slopes = [(b[1] - a[1]) / (b[0] - a[0]) for a, b in zip(top, top[1:])]
        bevel = [index for index, slope in enumerate(slopes) if not isclose(slope, 0, abs_tol=1e-8)]
        if bevel:
            first, last = bevel[0], bevel[-1]
            slope = slopes[first]
            if (first == 0 or slope <= 0 or bevel != list(range(first, last + 1))
                    or any(not isclose(slopes[index], slope, abs_tol=1e-8) for index in bevel)):
                raise ValueError("수평 상면과 하나의 직선 개선면이 있는 단면에서 두께를 변경할 수 있습니다.")
            shoulder_x, surface_y = top[first]
            shoulder_x -= delta / slope
            if not top[0][0] < shoulder_x < top[last + 1][0]:
                raise ValueError("지정한 두께에서는 개선면 또는 상면 길이가 부족합니다.")
            flat = tuple(point for point in top[:first] if point[0] < shoulder_x)
            top = (*flat, (shoulder_x, surface_y), *((x, y + delta) for x, y in top[last + 1:]))
        bottom = tuple((x, y + delta) for x, y in bottom)
        return replace(self, top=orient(top), bottom=orient(bottom))

    @property
    def overall_length(self):
        members = self.members()
        return members[-1].top[-1][0] - members[0].top[0][0]

    def with_butt_length(self, length):
        if self.butt_gap is None:
            raise ValueError("맞대기 대칭 단면에서 전체 길이를 변경할 수 있습니다.")
        delta = (length - self.overall_length) / 2
        outer_index = 0 if self.butt_edge == "right" else -1
        neighbor = 1 if outer_index == 0 else -2
        if self.top[outer_index][0] != self.bottom[outer_index][0]:
            raise ValueError("바깥 끝면이 수직인 맞대기 단면에서 전체 길이를 변경할 수 있습니다.")

        def extend(chain):
            points = list(chain)
            x, y = points[outer_index]
            if not isclose(y, points[neighbor][1], abs_tol=1e-8):
                raise ValueError("바깥쪽 상·하면이 수평인 맞대기 단면에서 전체 길이를 변경할 수 있습니다.")
            new_x = x - delta if outer_index == 0 else x + delta
            if (outer_index == 0 and new_x >= points[neighbor][0]
                    or outer_index == -1 and new_x <= points[neighbor][0]):
                raise ValueError("지정한 길이가 너무 짧아 기존 개선면 또는 바깥쪽 형상을 유지할 수 없습니다.")
            points[outer_index] = (new_x, y)
            return tuple(points)

        return replace(self, top=extend(self.top), bottom=extend(self.bottom))

    def member_at(self, x):
        members = self.members()
        return members[0] if len(members) == 1 or x < 0 else members[1]

    @staticmethod
    def smooth_cap(points):
        if len(points) < 3 or any(b[0] <= a[0] for a, b in zip(points, points[1:])):
            return points
        slopes = [(b[1] - a[1]) / (b[0] - a[0]) for a, b in zip(points, points[1:])]
        tangents = (0, *(2 * a * b / (a + b) if a * b > 0 else 0
                        for a, b in zip(slopes, slopes[1:])), 0)
        curve = [points[0]]
        for (x1, y1), (x2, y2), m1, m2 in zip(points, points[1:], tangents, tangents[1:]):
            width = x2 - x1
            for index in range(1, 8):
                t = index / 8
                y = ((1 - t)**2 * ((1 + 2 * t) * y1 + t * width * m1)
                     + t**2 * ((3 - 2 * t) * y2 - (1 - t) * width * m2))
                curve.append((x1 + t * width, y))
            curve.append((x2, y2))
        return curve

    def filled_butt_joint(self, outer_height, root_height):
        left, right = self.members()

        def joined_chain(chain, bulge):
            # Find the inner bevel shoulder, stepping over any flat root land.
            slopes = [not isclose(a[1], b[1], abs_tol=1e-9) for a, b in zip(chain, chain[1:])]
            shoulder = next((i for i in range(len(slopes) - 1, -1, -1) if slopes[i]), None)
            if shoulder is None:
                prefix = chain
            else:
                while shoulder > 0 and slopes[shoulder - 1]:
                    shoulder -= 1
                prefix = chain[:shoulder + 1]
            x, depth = prefix[-1]
            if bulge and shoulder is None and x == 0:
                # A square butt with zero gap still needs a finite cap width.
                x = max(chain[0][0], -2.0)
                prefix = tuple(point for point in chain if point[0] < x) + ((x, depth),)
            mirror = tuple((-px, y) for px, y in reversed(prefix))
            if x == 0:
                return (*prefix, *mirror[1:])
            cap = tuple((x * (1 - 2 * t), depth + bulge * sin(pi * t))
                        for t in (index / 20 for index in range(1, 20))) if bulge else ()
            return (*prefix, *cap, *mirror)

        def manual_chain(points, left_chain, right_chain, upper):
            if len(points) < 2 or any(b[0] <= a[0] for a, b in zip(points, points[1:])):
                raise ValueError("덧살 점을 왼쪽에서 오른쪽 순서로 두 개 이상 지정하세요.")
            start, end = points[0][0], points[-1][0]
            if not (left_chain[0][0] <= start <= left_chain[-1][0]
                    and right_chain[0][0] <= end <= right_chain[-1][0]):
                raise ValueError("시작점과 끝점은 각각 왼쪽과 오른쪽 모재 위에 지정하세요.")
            points = ((start, self.height(left_chain, start)), *points[1:-1], (end, self.height(right_chain, end)))
            points = self.smooth_cap(points)
            for member in (left_chain, right_chain):
                stations = {x for x, _ in (*member, *points)
                            if max(start, member[0][0]) <= x <= min(end, member[-1][0])}
                for x in stations:
                    delta = self.height(points, x) - self.height(member, x)
                    if (upper and delta > 1e-8) or (not upper and delta < -1e-8):
                        raise ValueError("덧살 윤곽이 모재 안쪽을 지나갑니다.")
            return (*(p for p in left_chain if p[0] < start), *points,
                    *(p for p in right_chain if p[0] > end))

        top = (manual_chain(self.manual_outer, left.top, right.top, True) if self.manual_outer
               else joined_chain(left.top, -outer_height))
        bottom = (manual_chain(self.manual_root, left.bottom, right.bottom, False) if self.manual_root
                  else joined_chain(left.bottom, root_height))
        if (self.manual_outer or self.manual_root) and any(
                self.height(top, x) > self.height(bottom, x) for x, _ in (*top, *bottom)):
            raise ValueError("외곽 덧살과 루트 덧살의 윤곽이 서로 교차합니다.")
        return PlateOutline(top, bottom)

    @staticmethod
    def height(chain, x):
        for (left, a), (right, b) in zip(chain, chain[1:]):
            if left <= x <= right:
                return a + (b - a) * (x - left) / (right - left)
        return chain[0 if x < chain[0][0] else -1][1]

    @classmethod
    def from_polygon(cls, points):
        points = list(points)
        if len(points) > 1 and hypot(*(a - b for a, b in zip(points[0], points[-1]))) < 1e-6:
            points.pop()
        if len(points) < 3 or len(set(points)) != len(points):
            raise ValueError("서로 다른 꼭짓점을 세 개 이상 지정하세요.")
        left, right = min(x for x, _ in points), max(x for x, _ in points)
        if not left <= 0 <= right or left == right:
            raise ValueError("외곽선에 X=0 기준선을 포함하세요. 바깥 모서리가 X=0이어도 됩니다.")
        edges = list(zip(points, points[1:] + points[:1]))
        if sum(a * d - c * b for (a, b), (c, d) in edges) < 0:
            edges = [(b, a) for a, b in edges]
        ends = [a[0] for a, b in edges if a[0] == b[0]]
        if len(ends) != len(set(ends)) or any(x not in (left, right) for x in ends):
            raise ValueError("윗면·아랫면은 X 방향을 되돌아가지 않게 그리고 양 끝에서 연결하세요.")

        def chain(parts):
            parts = sorted(parts)
            if (not parts or parts[0][0][0] != left or parts[-1][1][0] != right
                    or any(a[1] != b[0] for a, b in zip(parts, parts[1:]))):
                raise ValueError("윗면과 아랫면을 각각 한 줄로 연결하세요.")
            return (parts[0][0], *(b for _, b in parts))

        top = chain((a, b) for a, b in edges if a[0] < b[0])
        bottom = chain((b, a) for a, b in edges if b[0] < a[0])
        samples = {x for x, _ in (*top, *bottom)} | {(left + right) / 2}
        if any(cls.height(bottom, x) - cls.height(top, x) < (0 if x in (left, right) else 1e-8)
               for x in samples):
            raise ValueError("윗면과 아랫면이 교차하거나 판의 두께가 너무 얇습니다.")
        return cls(top, bottom)


@dataclass(frozen=True)
class SideMount:
    x: float
    depth: float
    tangent: int
    inward: int
    outline: PlateOutline
    surface_top: float
    surface_bottom: float
    source_id: str | None = None
    station: float | None = None

    def point(self, u, v):
        return self.x + self.inward * v, self.depth + self.tangent * u

    def moved(self, depth, remember=True):
        shift = (self.depth - depth) * self.tangent
        outline = PlateOutline(tuple((u + shift, v) for u, v in self.outline.top),
                               tuple((u + shift, v) for u, v in self.outline.bottom))
        station = depth - self.surface_top if remember else self.station
        return replace(self, depth=depth, outline=outline, station=station)

    def vertices(self):
        return tuple(self.point(u, v) for u, v in (*self.outline.top, *reversed(self.outline.bottom)))

    @classmethod
    def attach(cls, face, edge_x, depth, tangent, inward, top, bottom, source_id=None, station=None):
        outline = PlateOutline.from_polygon([((y - depth) * tangent, (x - edge_x) * inward) for x, y in face])
        return cls(edge_x, depth, tangent, inward, outline, top, bottom, source_id,
                   depth - top if station is None else station)

    def follow(self, face, wedge_length):
        edge_x = (min if self.inward > 0 else max)(x for x, _ in face)
        spans = [(min(a, b), max(a, b)) for (x, a), (other_x, b) in zip(face, (*face[1:], face[0]))
                 if isclose(x, edge_x, abs_tol=1e-8) and isclose(other_x, edge_x, abs_tol=1e-8)]
        if not spans:
            return None
        top, bottom = max(spans, key=lambda span: span[1] - span[0])
        if bottom - top < wedge_length:
            return None
        station = self.station if self.station is not None else self.depth - self.surface_top
        depth = max(top + wedge_length, min(bottom, top + station))
        return self.attach(face, edge_x, depth, self.tangent, self.inward, top, bottom, self.source_id, station)


class Drawing(tuple):
    """Four existing drawing fields with an identity preserved by geometry edits."""

    def __new__(cls, values, uid=None):
        drawing = super().__new__(cls, values)
        drawing.uid = uid or uuid4().hex
        return drawing


def face_signature(face):
    return {(round(x, 7), round(y, 7)) for x, y in face}


def surface_hit(origin, vector, depth, incline, edge, cap=None, vertices=None):
    """Find the first forward intersection with the two plate segments."""
    x, y = origin
    dx, dy = vector
    hits = []
    left_edge, right_edge = (-edge, depth), (edge, depth - incline * edge)
    if vertices is None:
        vertices = ([left_edge, *cap_vertices(*cap, incline=incline), right_edge] if cap
                    else [left_edge, (0, depth), right_edge])
    for (left, left_y), (right, right_y) in zip(vertices, vertices[1:]):
        slope = (right_y - left_y) / (right - left)
        intercept = left_y - slope * left
        denominator = dy - slope * dx
        if abs(denominator) < 1e-9:
            continue
        distance = (intercept + slope * x - y) / denominator
        hit_x = x + distance * dx
        if distance > 1e-8 and left <= hit_x <= right:
            hits.append((distance, (hit_x, intercept + slope * hit_x), slope))
    return min(hits, default=None)


def reflected_vector(vector, slope):
    dx, dy = vector
    normal_projection = (dy - slope * dx) / (1 + slope * slope)
    return dx + 2 * slope * normal_projection, dy - 2 * normal_projection


def beamset_color(index, color):
    if index == 1:
        return "#2563eb" if color == "#a1258b" else "#3949ab"
    palette = (color, "#2563eb", "#d97706", "#7c3aed", "#15803d")
    return palette[index % len(palette)]


def aperture_center(beamset, element_count, reverse_elements):
    center = beamset.first_element - 1 + (beamset.aperture - 1) / 2
    return element_count - 1 - center if reverse_elements else center


def element_order(beamset, probe_order):
    return probe_order if beamset.reverse_elements is None else beamset.reverse_elements


def beam_entry_offset(beamset, pitch, element_count, reverse_elements=False):
    center = aperture_center(beamset, element_count, reverse_elements)
    travel = (center - 15.5) * pitch
    if travel >= 0:
        available = 3.5 - beamset.entry_offset
        full_travel = max(0, (element_count - 1 - 15.5) * pitch)
    else:
        available = beamset.entry_offset + 40.8
        full_travel = 15.5 * pitch
    return beamset.entry_offset + travel * min(1, available / full_travel) if full_travel else beamset.entry_offset


def interface_vectors(angle, direction, slope, wedge_speed, part_speed):
    """Return incidence and refraction vectors measured from the local normal."""
    theta = radians(angle)
    ratio = wedge_speed / part_speed * sin(theta)
    if abs(ratio) > 1:
        return None
    incidence = asin(ratio)
    norm = hypot(1, slope)

    def vector(value):
        tangent, normal = direction * sin(value), cos(value)
        return (tangent - slope * normal) / norm, (slope * tangent + normal) / norm

    return vector(incidence), vector(theta), degrees(incidence)


def probe_rays(position, direction, kind, color, thickness, incline, edge, representative=False,
               beamsets=None, pitch=0.6, element_count=64, wedge_speed=2.4, part_speed=3.24,
               reverse_elements=False, wedge=WedgeProfile(), caps=(None, None), outline=None):
    if outline and outline.butt_gap is not None:
        if kind == "TOFD":
            return
        outline = outline.member_at(position + direction * (wedge.rear + WEDGE_FRONT) / 2)

    def local(u, depth):
        x = position + direction * u
        surface = PlateOutline.height(outline.top, x) if outline else -incline * max(x, 0)
        return x, surface + depth

    if kind == "TOFD":
        target = thickness * .65
        if outline:
            top = PlateOutline.height(outline.top, 0)
            target = top + .65 * (PlateOutline.height(outline.bottom, 0) - top)
        yield color, [local(-18, -20), local(-7, 0), (0, target)]
        return
    if beamsets is None:
        beamsets = [Beamset(55, 55)] if kind == "일반 UT" else [Beamset()]

    def side_exit(origin, vector):
        dx, dy = vector
        if abs(dx) < 1e-9:
            return origin
        x = outline.top[-1 if dx > 0 else 0][0] if outline else edge if dx > 0 else -edge
        return x, origin[1] + (x - origin[0]) * dy / dx

    def custom_hit(origin, vector):
        hits = []
        for face, chain in (("top", outline.top), ("bottom", outline.bottom)):
            hit = surface_hit(origin, vector, 0, 0, edge, vertices=chain)
            if hit:
                hits.append((*hit, face))
        if abs(vector[0]) > 1e-9:
            end = -1 if vector[0] > 0 else 0
            x, y = side_exit(origin, vector)
            distance = (x - origin[0]) / vector[0]
            if distance > 1e-8 and outline.top[end][1] <= y <= outline.bottom[end][1]:
                hits.append((distance, (x, y), 0, "side"))
        return min(hits, default=None)

    for index, beamset in enumerate(beamsets):
        sweep = beamset.angles()
        angles = (sweep[len(sweep) // 2],) if representative else sweep
        reversed_order = element_order(beamset, reverse_elements)
        start = beam_entry_offset(beamset, pitch, element_count, reversed_order)
        beam_color = beamset_color(index, color)
        center = aperture_center(beamset, element_count, reversed_order) / max(1, element_count - 1)
        source = local(*wedge.transducer_point(center, pitch, element_count))
        for angle in angles:
            if beamset.use_refraction and outline:
                candidates = []
                for (left, a), (right, b) in zip(outline.top, outline.top[1:]):
                    slope = (b - a) / (right - left)
                    vectors = interface_vectors(angle, direction, slope, wedge_speed, part_speed)
                    if vectors is None:
                        continue
                    incident, refracted, _ = vectors
                    hit = custom_hit(source, incident)
                    if hit and hit[3] == "top" and left <= hit[1][0] <= right:
                        candidates.append((hit[0], hit[1], refracted))
                if not candidates:
                    continue
                _, entry, vector = min(candidates)
                if not wedge.rear <= direction * (entry[0] - position) <= WEDGE_FRONT:
                    continue
            elif beamset.use_refraction:
                slope = -incline if position > 0 else 0
                vectors = interface_vectors(angle, direction, slope, wedge_speed, part_speed)
                if vectors is None:
                    continue
                incident, vector, _ = vectors
                interface = surface_hit(source, incident, 0, incline, edge)
                if interface is None or interface[2] != slope:
                    continue
                entry = interface[1]
                contact = direction * (entry[0] - position)
                if not wedge.rear <= contact <= WEDGE_FRONT:
                    continue
            else:
                contact = start + (angle - 35) * 0.12
                entry = local(contact, 0)
                left, right = (outline.top[0][0], outline.top[-1][0]) if outline else (-edge, edge)
                if not left <= entry[0] <= right or not wedge.rear <= contact <= WEDGE_FRONT:
                    continue
                theta = radians(angle)
                vector = (direction * sin(theta), cos(theta))
            if outline:
                hit = custom_hit(entry, vector)
                if not hit:
                    continue
                _, end, slope, face = hit
                path = [source, entry, end]
                if face == "bottom":
                    after = custom_hit(end, reflected_vector(vector, slope))
                    if after:
                        path.append(after[1])
                yield beam_color, path
                continue
            backwall = surface_hit(entry, vector, thickness, incline, edge, caps[1])
            if backwall is None:
                yield beam_color, [source, entry, side_exit(entry, vector)]
                continue
            _, bounce, slope = backwall
            outgoing = reflected_vector(vector, slope)
            top = surface_hit(bounce, outgoing, 0, incline, edge, caps[0])
            end = top[1] if top else side_exit(bounce, outgoing)
            yield beam_color, [source, entry, bounce, end]


def beamtool_workspace_project(path: Path) -> dict:
    """Convert a BeamTool 8 (.ebwk) workspace XML into a validated workbench project dict."""
    root = ElementTree.parse(path).getroot()
    if root.tag != "Workspace" or root.get("Version") != "8":
        raise ValueError("BeamTool 8 워크스페이스(.ebwk) 형식이 아닙니다.")

    def read_float(element, attr, default):
        if element is None:
            return default
        raw = element.get(attr)
        if raw in (None, ""):
            return default
        try:
            value = float(raw)
        except ValueError:
            return default
        return value if isfinite(value) else default

    def read_int(element, attr, default):
        return int(round(read_float(element, attr, default)))

    def clamp(value, low, high):
        return max(low, min(high, value))

    piece_elem = next((elem for elem in root.iter("Piece") if elem.attrib), None)
    piece_length = clamp(read_float(piece_elem, "Length", 200.0), 160.0, 1000.0)
    piece_width = clamp(read_float(piece_elem, "Width", 100.0), 1.0, 10000.0)
    thickness = clamp(read_float(piece_elem, "Thickness", 10.0), 5.0, 30.0)
    material = ((piece_elem.get("MaterialName") if piece_elem is not None else None) or "Steel 1020").strip() or "Steel 1020"
    compression = clamp(read_float(piece_elem, "Velocity", 5.89), 0.1, 20.0)
    shear = clamp(read_float(piece_elem, "VelocityShear", 3.24), 0.1, compression)
    index_offset = clamp(read_float(piece_elem, "IndexOffset", 0.0), -piece_length / 2, piece_length / 2)
    haz_width = clamp(read_float(piece_elem, "HAZWidth", 5.0), 0.0, 30.0)
    reflect_cap = piece_elem is not None and piece_elem.get("ReflectCap") == "1"

    weld_geom = piece_elem.find("WeldGeometry") if piece_elem is not None else None
    upper_fill = weld_geom.find("UpperFill") if weld_geom is not None else None
    root_elem = weld_geom.find("Root") if weld_geom is not None else None
    top_cap = weld_geom.find("TopCap") if weld_geom is not None else None
    bottom_cap = weld_geom.find("BottomCap") if weld_geom is not None else None

    weld = (
        haz_width,
        clamp(read_float(upper_fill, "Angle", 30.0), 0.0, 60.0),
        clamp(read_float(root_elem, "Height", 2.0), 0.0, 5.0),
        clamp(read_float(root_elem, "GapWidth", 2.0), 0.0, 20.0),
        clamp(read_float(top_cap, "Height", 2.0), 0.0, 10.0),
        clamp(read_float(bottom_cap, "Height", 2.0), 0.0, 10.0),
    )
    cap_overlaps = (
        clamp(read_float(top_cap, "Overlap", 2.0), 0.0, 20.0),
        clamp(read_float(bottom_cap, "Overlap", 2.0), 0.0, 20.0),
    )

    kind_map = {"PA": "PA", "TOFD": "TOFD", "UT": "일반 UT", "Conventional": "일반 UT"}
    raw_probes = list(root.iter("Probe"))
    label_counts = {}
    for elem in raw_probes:
        name = (elem.get("Label") or "").strip()
        label_counts[name] = label_counts.get(name, 0) + 1

    probes = []
    focus_note = ""
    for idx, probe_elem in enumerate(raw_probes, 1):
        kind = kind_map.get((probe_elem.get("Type") or "PA").strip(), "PA")
        front = read_float(probe_elem, "FrontPosition", -20.0)
        mirrored = probe_elem.get("Mirrored") == "1"
        if front < 0 or (front == 0 and not mirrored):
            position = clamp(front - WEDGE_FRONT, -75.0, -10.0)
            side_name = "좌측"
        else:
            position = clamp(front + WEDGE_FRONT, 10.0, 75.0)
            side_name = "우측"
        base_label = (probe_elem.get("Label") or f"{kind} {idx}").strip()
        label = f"{base_label} ({side_name})" if label_counts.get(base_label, 0) > 1 else base_label
        scan_z = clamp(read_float(probe_elem, "SidePosition", 0.0), 0.0, piece_width)
        enabled = probe_elem.get("DisplayOnDrawing", "1") != "0"

        hardware = HARDWARE_DEFAULTS.copy()
        transducer = probe_elem.find("Transducer")
        if transducer is not None:
            elements = clamp(read_int(transducer, "TotalElements", hardware["elements"]), 1, 4096)
            pitch = clamp(read_float(transducer, "ElementPitch", hardware["pitch"]), 0.01, 1000.0)
            element_width = clamp(read_float(transducer, "ElementWidth", pitch), 0.01, pitch)
            hardware.update(
                transducer_part=(transducer.get("PartNumber") or "").strip(),
                frequency=clamp(read_float(transducer, "Frequency", hardware["frequency"]), 0.1, 1000.0),
                elements=elements,
                pitch=pitch,
                element_width=element_width,
                passive_width=clamp(read_float(transducer, "ElementPassiveWidth", hardware["passive_width"]), 0.1, 1000.0),
                reverse_elements=transducer.get("TransducerReversed") == "1",
                instrument=clamp(read_int(transducer, "InstrumentID", 1), 1, 4096),
                channel=clamp(read_int(transducer, "StartChannel", 1), 1, 65536),
            )
        wedge = probe_elem.find("Wedge")
        if wedge is not None:
            wedge_x = clamp(read_float(wedge, "X", hardware["wedge_x"]), 0.01, 1000.0)
            wedge_xt = clamp(read_float(wedge, "Xt", hardware["wedge_xt"]), 0.0, 1000.0)
            wedge_z = clamp(read_float(wedge, "Z", hardware["wedge_z"]), 0.01, 1000.0)
            wedge_height = clamp(read_float(wedge, "Height", hardware["wedge_height"]), 0.1, 1000.0)
            wedge_angle = clamp(read_float(wedge, "Angle", hardware["angle"]), 0.0, 89.9)
            hardware.update(
                wedge_part=(wedge.get("PartNumber") or "").strip(),
                velocity=clamp(read_float(wedge, "Velocity", hardware["velocity"]), 0.1, 1000.0),
                wedge_width=clamp(read_float(wedge, "Width", hardware["wedge_width"]), 0.1, 1000.0),
                angle=wedge_angle,
                wedge_height=wedge_height,
                wedge_x=wedge_x,
                wedge_xt=wedge_xt,
                wedge_z=wedge_z,
                wedge_length=clamp(wedge_x + wedge_xt, 5.0, 1000.0),
                use_element_origin=True,
            )
            if not valid_element_origin(hardware):
                hardware["use_element_origin"] = False

        beamsets = []
        for bs_elem in probe_elem.iter("Beamset"):
            beams = list(bs_elem.iter("Beam"))
            beam_angles = [read_float(b, "RefractedAngle", None) for b in beams]
            beam_angles = [a for a in beam_angles if a is not None]
            default_start = min(beam_angles) if beam_angles else 40.0
            default_stop = max(beam_angles) if beam_angles else 70.0
            start = clamp(read_float(bs_elem, "AngleMin", default_start), 0.0, 80.0)
            stop = clamp(read_float(bs_elem, "AngleMax", default_stop), start, 80.0)
            num_beams = read_int(bs_elem, "NumBeams", len(beam_angles) or 1)
            step = clamp(round((stop - start) / (num_beams - 1), 4), 0.1, 80.0) if num_beams > 1 and stop > start else 1.0
            first_el = clamp(read_int(bs_elem, "StartElement", 1), 1, hardware["elements"])
            aperture = clamp(read_int(bs_elem, "ApertureElements", hardware["elements"]),
                             1, hardware["elements"] - first_el + 1)
            beamsets.append(asdict(Beamset(start=start, stop=stop, step=step,
                                           first_element=first_el, aperture=aperture)))
            if not focus_note:
                fl = read_float(bs_elem, "FocusLength", 0.0)
                gs = read_float(bs_elem, "GateStart", 0.0)
                gl = read_float(bs_elem, "GateLength", 0.0)
                if fl or gs or gl:
                    focus_note = f"BeamTool 기록: 초점거리 {fl:g} mm / Gate 시작 {gs:g} mm · 길이 {gl:g} mm"

        probes.append({
            "kind": kind,
            "label": label,
            "position": position,
            "scan_z": scan_z,
            "enabled": enabled,
            "hardware": hardware,
            "beamsets": beamsets,
        })

    def join_attrs(*attrs):
        return " / ".join(val for attr in attrs if (val := (root.get(attr) or "").strip()))

    metadata = {"project": join_attrs("Project", "ProjectName", "WeldID") or path.stem}
    if instrument := join_attrs("InstrumentManufacturer", "InstrumentModel"):
        metadata["instrument"] = instrument
    if setup := join_attrs("ProcedureID", "Procedure"):
        metadata["setup"] = setup
    if focus_note:
        metadata["focus"] = focus_note
    metadata["remarks"] = (root.get("Notes") or "").strip() or f"BeamTool 8 워크스페이스({path.name})에서 불러옴"

    raw_project = {
        "format": "ultrasonic-workbench",
        "version": 1,
        "piece": {
            "piece_shape": "평판",
            "piece_length": piece_length,
            "piece_width": piece_width,
            "thickness": thickness,
            "material": material,
            "compression": compression,
            "shear": shear,
            "index_offset": index_offset,
            "custom_slope_angle": 0.0,
            "outline": None,
            "outline_id": None,
        },
        "weld": weld,
        "cap_overlaps": cap_overlaps,
        "beams_in_caps": (reflect_cap, reflect_cap),
        "show_auto_reinforcement": False,
        "reinforcement_sizes": (2.0, 2.0),
        "show_probe_index": True,
        "probes": probes,
        "next_probe": len(probes) + 1,
        "section": [],
        "plan": [],
        "draft": None,
        "report_metadata": metadata,
    }
    return Viewer.decode_project(raw_project)


class Viewer:
    def __init__(self, root):
        self.root = root
        self.project_path = None
        self.report_metadata = {}
        root.title("초음파 검사 단면 작업대")
        root.geometry("1150x720")
        root.minsize(780, 500)
        self.show_probe_index = tk.BooleanVar(value=True)
        self.show_probes = tk.BooleanVar(value=True)
        self.show_auto_reinforcement = tk.BooleanVar(value=False)
        self.reinforcement_sizes = (1.0, 0.5)
        self.draw_tool = tk.StringVar(value="선택")
        self.snap_drawing = tk.BooleanVar(value=True)
        self.snap_origin = tk.BooleanVar(value=True)
        self.ortho_drawing = tk.BooleanVar(value=False)
        self.annotations = {}
        self.annotation_views = {}
        self.annotation_history = []
        self.annotation_start = None
        self.outline_points = []
        self.outline_draft = None
        self.side_placement = None
        self.saved_side_mounts = None
        self.mount_controls = {}
        self.piece_outline = None
        self.piece_outline_id = None
        self.manual_cap_draft = None
        self.annotation_selection = None
        self.annotation_drag = None
        self.view_pan = {}
        self.pan_drag = None
        menu = tk.Menu(root)
        file_menu = tk.Menu(menu, tearoff=False)
        file_menu.add_command(label="새 기본 프로젝트", command=self.new_default_project)
        file_menu.add_command(label="프로젝트 열기…", accelerator="Ctrl+Shift+O", command=self.open_project)
        file_menu.add_command(label="프로젝트 저장", accelerator="Ctrl+S", command=self.save_project)
        file_menu.add_command(label="프로젝트 다른 이름으로 저장…", command=lambda: self.save_project(save_as=True))
        file_menu.add_command(label="검토서 출력…", command=self.configure_report)
        file_menu.add_separator()
        file_menu.add_command(label="BeamTool 8 설정 열기…", accelerator="Ctrl+O", command=self.open_workspace)
        file_menu.add_separator()
        file_menu.add_command(label="닫기", command=self.close_project)
        root.protocol("WM_DELETE_WINDOW", self.close_project)
        menu.add_cascade(label="파일", menu=file_menu)
        edit_menu = tk.Menu(menu, tearoff=False)
        edit_menu.add_command(label="선 묶기", command=self.join_annotations)
        menu.add_cascade(label="편집", menu=edit_menu)
        view_menu = tk.Menu(menu, tearoff=False)
        view_menu.add_command(label="단면 스케치", command=lambda: self.tabs.select(self.canvas))
        view_menu.add_command(label="파일 설정", command=lambda: self.tabs.select(self.settings))
        view_menu.add_separator()
        view_menu.add_command(label="화면 맞춤", command=self.fit_view)
        view_menu.add_checkbutton(label="웨지 인덱스 치수", variable=self.show_probe_index, command=self.draw)
        view_menu.add_command(label="3D 측면 보기", command=self.side_view)
        menu.add_cascade(label="보기", menu=view_menu)
        root.configure(menu=menu)
        root.bind("<Control-o>", lambda _event: self.open_workspace())
        root.bind("<Control-Shift-O>", lambda _event: self.open_project())
        root.bind("<Control-s>", lambda _event: self.save_project())

        header = ttk.Frame(root, padding=(12, 6))
        header.pack(fill="x")
        ttk.Button(header, text="설정 열기…", command=self.open_workspace).pack(side="left")
        ttk.Button(header, text="시험체 설정…", command=self.configure_piece).pack(side="left", padx=(4, 0))
        ttk.Button(header, text="새 시험체 그리기", command=self.start_piece_outline).pack(side="left", padx=(4, 0))
        ttk.Button(header, text="용접부 설정…", command=self.configure_weld).pack(side="left")
        ttk.Button(header, text="장비 설정…", command=self.configure_instrument).pack(side="left", padx=(4, 0))
        probe_button = ttk.Menubutton(header, text="탐촉자 추가 ▾")
        probe_menu = tk.Menu(probe_button, tearoff=False)
        for label in PROBE_KINDS:
            probe_menu.add_command(label=label, command=lambda kind=label: self.add_probe_type(kind))
        probe_button.configure(menu=probe_menu)
        probe_button.pack(side="left", padx=(4, 0))
        ttk.Checkbutton(header, text="탐촉자 표시", variable=self.show_probes, command=self.draw).pack(side="left", padx=4)
        ttk.Separator(header, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Button(header, text="단면 스케치", command=lambda: self.tabs.select(self.canvas)).pack(side="left")
        ttk.Button(header, text="파일 설정", command=lambda: self.tabs.select(self.settings)).pack(side="left", padx=4)
        ttk.Button(header, text="검토서 출력…", command=self.configure_report).pack(side="right", padx=(4, 0))
        for label, command in (("확대", lambda: self.change_zoom(1.25)),
                               ("축소", lambda: self.change_zoom(0.8)),
                               ("화면 맞춤", self.fit_view)):
            ttk.Button(header, text=label, command=command).pack(side="left", padx=(4, 0))
        drawing_bar = ttk.Frame(root, padding=(12, 5))
        drawing_bar.pack(side="top", fill="x")
        for tool in DRAW_TOOLS[:-1]:
            ttk.Radiobutton(drawing_bar, text=tool, variable=self.draw_tool, value=tool,
                            command=self.choose_annotation_tool).pack(side="left", padx=(0, 7))
        ttk.Checkbutton(drawing_bar, text="1 mm 맞춤", variable=self.snap_drawing).pack(side="left", padx=5)
        ttk.Checkbutton(drawing_bar, text="0축 맞춤", variable=self.snap_origin).pack(side="left", padx=5)
        ttk.Checkbutton(drawing_bar, text="직교", variable=self.ortho_drawing).pack(side="left", padx=5)
        ttk.Button(drawing_bar, text="선택 삭제", command=self.delete_annotation).pack(side="left", padx=4)
        self.resize_button = ttk.Button(drawing_bar, text="도형 치수…", command=self.resize_annotation,
                                        state="disabled")
        self.resize_button.pack(side="left", padx=4)
        ttk.Button(drawing_bar, text="모서리 개선…", command=self.bevel_rectangle).pack(side="left", padx=4)
        ttk.Button(drawing_bar, text="실행 취소", command=self.undo_annotation).pack(side="left")
        self.drawing_status = ttk.Label(drawing_bar, text="도형을 클릭해 선택")
        self.drawing_status.pack(side="left", padx=10)
        coordinates = ttk.Frame(root, padding=(12, 3))
        coordinates.pack(side="top", fill="x")
        self.coordinate_x, self.coordinate_y = tk.StringVar(), tk.StringVar()
        self.locked_angle = tk.StringVar()
        ttk.Label(coordinates, text="X (mm)").pack(side="left")
        self.coordinate_axis = ttk.Label(coordinates, text="Y (mm)")
        for axis, variable in ((None, self.coordinate_x), (self.coordinate_axis, self.coordinate_y)):
            if axis is not None:
                axis.pack(side="left", padx=(8, 0))
            entry = ttk.Entry(coordinates, textvariable=variable, width=9)
            entry.pack(side="left", padx=4)
            entry.bind("<Return>", lambda _event: self.place_exact_point())
        ttk.Button(coordinates, text="좌표 지정", command=self.place_exact_point).pack(side="left", padx=5)
        ttk.Label(coordinates, text="각도 고정 (°)").pack(side="left", padx=(8, 0))
        ttk.Entry(coordinates, textvariable=self.locked_angle, width=6).pack(side="left", padx=4)
        ttk.Button(coordinates, text="외곽 꼭짓점", command=self.choose_outline_vertices).pack(side="left", padx=5)
        ttk.Button(coordinates, text="외곽선 닫아 적용", command=self.apply_piece_outline).pack(side="left", padx=5)
        ttk.Button(coordinates, text="맞대기 대칭 복사", command=self.mirror_butt_joint).pack(side="left", padx=5)
        ttk.Checkbutton(coordinates, text="외곽·루트 덧살 자동", variable=self.show_auto_reinforcement,
                        command=self.toggle_reinforcement).pack(side="left", padx=5)
        ttk.Button(coordinates, text="덧살 치수…", command=self.configure_reinforcement).pack(side="left", padx=5)
        cap_menu_button = ttk.Menubutton(coordinates, text="덧살 직접 그리기 ▾")
        cap_menu = tk.Menu(cap_menu_button, tearoff=False)
        cap_menu.add_command(label="외곽 덧살 그리기", command=lambda: self.start_manual_cap("manual_outer"))
        cap_menu.add_command(label="루트 덧살 그리기", command=lambda: self.start_manual_cap("manual_root"))
        cap_menu.add_command(label="그린 덧살 적용", command=self.apply_manual_cap)
        cap_menu.add_separator()
        cap_menu.add_command(label="외곽 덧살 자동으로", command=lambda: self.reset_manual_cap("manual_outer"))
        cap_menu.add_command(label="루트 덧살 자동으로", command=lambda: self.reset_manual_cap("manual_root"))
        cap_menu_button.configure(menu=cap_menu)
        cap_menu_button.pack(side="left", padx=5)
        root.bind("<Escape>", lambda _event: self.cancel_drawing())
        panels = ttk.Panedwindow(root, orient="horizontal")
        panels.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        controls = ttk.Frame(panels, padding=12, width=260)
        panels.add(controls, weight=0)
        tabs = ttk.Notebook(panels)
        panels.add(tabs, weight=1)
        self.canvas = tk.Canvas(tabs, background="#f1f5f9", highlightthickness=0)
        tabs.add(self.canvas, text="단면 스케치")
        self.plan = tk.Canvas(tabs, background="#f8fafc", highlightthickness=0)
        tabs.add(self.plan, text="평면도")
        self.scene = tk.Canvas(tabs, background="#f8fafc", highlightthickness=0)
        tabs.add(self.scene, text="3D 보기")
        self.yaw, self.pitch = radians(25), radians(25)
        self.drag_origin = None
        self.scene.bind("<Configure>", self.draw_scene)
        self.scene.bind("<ButtonPress-1>", self.start_orbit)
        self.scene.bind("<B1-Motion>", self.orbit)
        self.scene.bind("<MouseWheel>", self.scene_wheel)
        self.scene.bind("<Button-4>", self.scene_wheel)
        self.scene.bind("<Button-5>", self.scene_wheel)
        self.settings = tk.Text(tabs, wrap="none", state="disabled")
        tabs.add(self.settings, text="파일 설정")
        self.view_zoom = {view: 1.0 for view in (self.canvas, self.plan, self.scene)}
        self.tabs = tabs
        self.probes = []
        self.editing_beamset = None
        self.transducer_catalog = {
            f"Olympus / Evident · {name}": dict(zip(TRANSDUCER_COLUMNS,
                map(str, ("Olympus / Evident", name, frequency, elements, pitch, "", passive_width))))
            for name, (frequency, elements, pitch, passive_width) in OLYMPUS_PROBES.items()
        }
        for model in ZETEC_PRESETS:
            record = dict(zip(TRANSDUCER_COLUMNS, map(str, ("Zetec", *model))))
            self.transducer_catalog[f"Zetec · {model[0]}"] = record
        self.thickness = tk.DoubleVar(value=15.87)
        self.piece_shape = tk.StringVar(value="평판")
        self.custom_slope_angle = degrees(atan2(0.095, 1))
        self.piece_length = tk.DoubleVar(value=310)
        self.piece_width = tk.DoubleVar(value=200)
        self.index_offset = tk.DoubleVar(value=0)
        self.material = tk.StringVar(value="Steel 1020")
        self.compression = tk.DoubleVar(value=5.890)
        self.shear = tk.DoubleVar(value=3.240)
        self.weld = (5.0, 30.0, 2.0, 2.0, *self.reinforcement_sizes)
        self.cap_overlaps = (2.0, 2.0)
        self.beams_in_caps = (False, False)
        thickness_panel = ttk.Frame(controls)
        thickness_panel.pack(fill="x")
        self.thickness_slider = ttk.Frame(thickness_panel)
        self.thickness_slider.grid(row=0, column=0, sticky="ew")
        thickness_panel.columnconfigure(0, weight=1)
        self.slider(self.thickness_slider, "판 두께 (mm)", self.thickness, 5, 30,
                    on_change=self.refresh_probe_mounts)
        self.outline_thickness_panel = ttk.Frame(thickness_panel)
        self.outline_thickness_panel.grid(row=0, column=0, sticky="ew")
        self.outline_thickness_label = ttk.Label(self.outline_thickness_panel)
        self.outline_thickness_label.pack(anchor="w", pady=(6, 2))
        self.outline_thickness_button = ttk.Button(self.outline_thickness_panel, text="두께 변경…",
                                                  command=self.change_butt_thickness)
        self.outline_thickness_button.pack(anchor="w", pady=(0, 6))
        self.outline_thickness_panel.grid_remove()
        sidebar = tk.Canvas(controls, width=230, highlightthickness=0)
        scrollbar = ttk.Scrollbar(controls, orient="vertical", command=sidebar.yview)
        sidebar.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        sidebar.pack(side="left", fill="both", expand=True)
        self.probe_controls = ttk.Frame(sidebar)
        content = sidebar.create_window(0, 0, anchor="nw", window=self.probe_controls)
        self.probe_controls.bind("<Configure>", lambda _event: sidebar.configure(scrollregion=sidebar.bbox("all")))
        sidebar.bind("<Configure>", lambda event: sidebar.itemconfigure(content, width=event.width))
        self.next_probe = 1
        self.canvas.bind("<Configure>", self.draw)
        self.plan.bind("<Configure>", self.draw_plan)
        tabs.bind("<<NotebookTabChanged>>", self.draw_plan)
        tabs.bind("<<NotebookTabChanged>>", lambda _event: self.reset_annotation_tool(), add="+")
        tabs.bind("<<NotebookTabChanged>>", lambda _event: self.update_resize_button(), add="+")
        for canvas in (self.canvas, self.plan):
            self.annotations[canvas] = []
            self.view_pan[canvas] = (0, 0)
            canvas.bind("<Button-1>", self.annotation_click)
            canvas.bind("<Button-3>", self.finish_outline_stroke)
            canvas.bind("<Motion>", self.annotation_motion)
            canvas.bind("<Leave>", self.clear_crosshair)
            canvas.bind("<B1-Motion>", self.drag_canvas)
            canvas.bind("<ButtonRelease-1>", self.finish_canvas_drag)
            canvas.bind("<ButtonPress-2>", self.start_pan)
            canvas.bind("<B2-Motion>", self.pan_canvas)
            canvas.bind("<ButtonRelease-2>", self.finish_canvas_drag)
            canvas.bind("<MouseWheel>", self.wheel_zoom)
            canvas.bind("<Button-4>", self.wheel_zoom)
            canvas.bind("<Button-5>", self.wheel_zoom)
        self.saved_project = self.project_data()
        self.default_project_json = json.dumps(self.saved_project, ensure_ascii=False)

    def wheel_zoom(self, event):
        canvas = event.widget
        if canvas not in self.annotation_views:
            return "break"
        if event.x < 36 or event.y < 27:
            return "break"
        steps = (1 if event.num == 4 else -1) if event.num in (4, 5) else event.delta / 120
        old_zoom = self.view_zoom[canvas]
        self.view_zoom[canvas] = max(0.2, min(4.0, old_zoom * 1.2 ** steps))
        ratio = self.view_zoom[canvas] / old_zoom
        px, py = self.view_pan[canvas]
        center_x = (canvas.winfo_width() + 36) / 2 if canvas is self.plan else canvas.winfo_width() / 2
        if canvas is self.plan:
            center_y = (canvas.winfo_height() + 18) / 2
        else:
            index_count = len(self.weld_index_dimensions())
            reserve = 22 + index_count * 24 if index_count else 0
            center_y = (canvas.winfo_height() - reserve) / 2
        self.view_pan[canvas] = (px + (event.x - center_x - px) * (1 - ratio),
                                 py + (event.y - center_y - py) * (1 - ratio))
        (self.draw_plan if canvas is self.plan else self.draw)()
        return "break"

    def draw_rulers(self, canvas):
        ox, oy, scale, _ = self.annotation_views[canvas]
        width, height = canvas.winfo_width(), canvas.winfo_height()
        canvas.create_rectangle(0, 0, width, 27, fill="#e8eef5", outline="", tags=("ruler",))
        canvas.create_rectangle(0, 0, 36, height, fill="#e8eef5", outline="", tags=("ruler",))
        target = 56 / scale
        magnitude = 10 ** floor(log10(target))
        major = next(tick * magnitude for tick in (1, 2, 5, 10) if tick * magnitude >= target)
        minor = major / 5

        def marks(origin, sign, first, last):
            low, high = sorted(((first - origin) / (sign * scale), (last - origin) / (sign * scale)))
            for index in range(ceil(low / minor), floor(high / minor) + 1):
                value = index * minor
                yield origin + sign * value * scale, value, index % 5 == 0

        for px, value, labeled in marks(ox, 1, 37, width):
            canvas.create_line(px, 19 if labeled else 23, px, 27, fill="#64748b", tags=("ruler",))
            if labeled:
                canvas.create_text(px, 10, text=f"{value:g}", fill="#334155", tags=("ruler",))
        for py, value, labeled in marks(oy, -1, 28, height):
            canvas.create_line(28 if labeled else 32, py, 36, py, fill="#64748b", tags=("ruler",))
            if labeled:
                canvas.create_text(24, py, text=f"{value:g}", anchor="e", fill="#334155", tags=("ruler",))
        canvas.create_text(17, 12, text="mm", fill="#334155", tags=("ruler",))

    def start_pan(self, event):
        self.pan_drag = (event.widget, event.x, event.y, self.view_pan[event.widget])
        event.widget.configure(cursor="fleur")

    def pan_canvas(self, event):
        if not self.pan_drag or self.pan_drag[0] is not event.widget:
            return
        canvas, x, y, (px, py) = self.pan_drag
        self.view_pan[canvas] = (px + event.x - x, py + event.y - y)
        if canvas is self.plan:
            self.draw_plan()
        else:
            self.draw()

    def drag_canvas(self, event):
        if self.pan_drag:
            self.pan_canvas(event)
        else:
            self.drag_annotation(event)

    def finish_canvas_drag(self, event):
        if self.pan_drag and self.pan_drag[0] is event.widget:
            self.pan_drag = None
            event.widget.configure(cursor="")
        self.finish_annotation_drag(event)

    def start_piece_outline(self):
        self.manual_cap_draft = None
        self.tabs.select(self.canvas)
        if self.outline_draft is None:
            self.saved_side_mounts = [(probe[-2], probe[-2].get("side_mount")) for probe in self.probes]
            self.outline_draft = (self.annotations[self.canvas], self.annotation_history)
            self.annotations[self.canvas] = []
            self.annotation_history = []
            self.annotation_selection = None
        self.choose_outline_vertices()

    def choose_outline_vertices(self):
        if self.outline_draft is None:
            self.start_piece_outline()
            return
        self.tabs.select(self.canvas)
        self.canvas.focus_set()
        self.draw_tool.set("시험체 외곽선")
        self.choose_annotation_tool()

    def choose_annotation_tool(self):
        self.reset_annotation_tool()
        self.draw()

    def cancel_drawing(self):
        if self.manual_cap_draft is not None:
            self.manual_cap_draft = None
            self.reset_annotation_tool()
            self.draw()
            return
        if self.side_placement is not None:
            self.side_placement = None
            self.drawing_status.configure(text="측면 배치를 취소했습니다.")
            return
        if self.outline_draft is not None and self.tabs.select() == str(self.canvas):
            self.finish_outline_draft(apply=False)
            self.draw_tool.set("선택")
            self.reset_annotation_tool()
            self.fit_view()
        else:
            self.reset_annotation_tool()

    def reset_annotation_tool(self):
        self.annotation_start = None
        self.cancel_annotation_drag()
        for canvas in self.annotations:
            canvas.delete("annotation_preview")
            canvas.delete("drawing_crosshair")
        if hasattr(self, "plan"):
            self.coordinate_axis.configure(text="Z (mm)" if self.tabs.select() == str(self.plan) else "Y (mm)")
        tool = self.draw_tool.get()
        label = "도형을 클릭해 선택 · 끌어서 이동" if tool == "선택" else "문자를 놓을 위치를 클릭" if tool == "문자" else "시작점과 끝점을 클릭"
        if tool == "화면 이동":
            label = "도면을 마우스로 끌어 이동"
        elif tool == "시험체 외곽선":
            label = "좌클릭으로 연결 · 우클릭으로 현재 선 마감"
        self.drawing_status.configure(text=label)

    def annotation_point(self, event):
        origin_x, origin_y, scale, vertical = self.annotation_views[event.widget]
        x = (event.x - origin_x) / scale
        y = (event.y - origin_y) / (scale * vertical)
        if self.snap_drawing.get():
            x, y = round(x), round(y)
        if self.snap_origin.get() and self.draw_tool.get() not in ("선택", "화면 이동"):
            tolerance = min(8, scale * 0.5)
            if abs(event.x - origin_x) <= tolerance:
                x = 0.0
            if abs(event.y - origin_y) <= tolerance:
                y = 0.0
        if event.widget is self.canvas and self.outline_draft is not None and self.draw_tool.get() == "시험체 외곽선":
            vertices = [p for kind, a, b, _ in self.annotations[self.canvas] if kind == "선" for p in (a, b)]
            vertices.extend(self.outline_points)
            if vertices:
                def distance(p):
                    return hypot(event.x - (origin_x + p[0] * scale),
                                 event.y - (origin_y + p[1] * scale * vertical))

                nearest = min(vertices, key=distance)
                if distance(nearest) <= 7:
                    return nearest
        return x, y

    def drawing_angle(self):
        value = self.locked_angle.get().strip()
        if not value:
            return None
        angle = float(value)
        if not 0 <= angle <= 90:
            raise ValueError
        return angle

    @staticmethod
    def point_at_angle(start, point, angle):
        x, y = start
        if angle == 90:
            return point[0], y
        dx = abs(point[1] - y) * tan(radians(angle))
        return x + (dx if point[0] >= x else -dx), point[1]

    def constrain_point(self, canvas, point, *, lock_angle=True):
        tool = self.draw_tool.get()
        start = None
        if tool == "시험체 외곽선" and canvas is self.canvas and self.outline_points:
            start = self.outline_points[-1]
        elif self.annotation_start and self.annotation_start[0] is canvas:
            start = self.annotation_start[1]
        if start is not None and lock_angle and tool in ("선", "시험체 외곽선"):
            try:
                angle = self.drawing_angle()
            except ValueError:
                return point
            if angle is not None:
                return self.point_at_angle(start, point, angle)
        if not self.ortho_drawing.get() or tool not in ("선", "거리 치수"):
            return point
        if self.annotation_start is None or self.annotation_start[0] is not canvas:
            return point
        x, y = self.annotation_start[1]
        return (point[0], y) if abs(point[0] - x) >= abs(point[1] - y) else (x, point[1])

    def place_exact_point(self):
        canvas = next((view for view in self.annotations if self.tabs.select() == str(view)), None)
        if (canvas is None or canvas not in self.annotation_views
                or (self.manual_cap_draft is None and self.draw_tool.get() in ("선택", "화면 이동"))):
            return
        try:
            x, y = float(self.coordinate_x.get()), float(self.coordinate_y.get())
            if not (isfinite(x) and isfinite(y)):
                raise ValueError
        except ValueError:
            self.drawing_status.configure(text="유효한 mm 좌표를 입력하세요.")
            return
        self.place_annotation(canvas, (x, -y if canvas is self.canvas else y), lock_angle=False)

    def annotation_click(self, event):
        canvas = event.widget
        if canvas not in self.annotation_views or event.x < 36 or event.y < 27:
            return
        if self.manual_cap_draft is not None:
            self.place_annotation(canvas, self.annotation_point(event))
            return
        if self.side_placement is not None and canvas is self.canvas:
            self.place_side_probe(event)
            return
        tool = self.draw_tool.get()
        if tool == "화면 이동":
            self.start_pan(event)
            return
        if self.outline_draft is not None and canvas is not self.canvas:
            return
        point = self.annotation_point(event)
        if tool == "선택":
            self.annotation_selection = None
            for item in reversed(canvas.find_overlapping(event.x - 4, event.y - 4, event.x + 4, event.y + 4)):
                tag = next((tag for tag in canvas.gettags(item) if tag.startswith("annotation_index_")), None)
                if tag:
                    self.annotation_selection = (canvas, int(tag.rsplit("_", 1)[1]))
                    break
            if self.annotation_selection is None:
                x, y = point
                for index in range(len(self.annotations[canvas]) - 1, -1, -1):
                    kind, (x1, y1), (x2, y2), _ = self.annotations[canvas][index]
                    if ((kind == "사각형" and min(x1, x2) <= x <= max(x1, x2) and min(y1, y2) <= y <= max(y1, y2))
                            or (kind == "원" and hypot(x - x1, y - y1) <= hypot(x2 - x1, y2 - y1))):
                        self.annotation_selection = (canvas, index)
                        break
            if self.annotation_selection:
                self.annotation_drag = (canvas, self.annotation_selection[1], point, self.annotations[canvas][:])
            self.render_annotations(canvas)
            return
        self.place_annotation(canvas, point)

    def place_annotation(self, canvas, point, *, lock_angle=True):
        if self.manual_cap_draft is not None:
            if canvas is self.canvas:
                _, points = self.manual_cap_draft
                points.append(point)
                self.drawing_status.configure(text=f"덧살 점 {len(points)}개 · 메뉴에서 그린 덧살 적용 · Esc 취소")
                self.draw()
            return
        if self.outline_draft is not None and canvas is not self.canvas:
            self.drawing_status.configure(text="새 시험체는 단면 탭에서 그리세요.")
            return
        tool = self.draw_tool.get()
        if lock_angle and tool in ("선", "시험체 외곽선"):
            try:
                self.drawing_angle()
            except ValueError:
                self.drawing_status.configure(text="각도 고정에 0~90°를 입력하거나 칸을 비우세요.")
                return
        point = self.constrain_point(canvas, point, lock_angle=lock_angle)
        if tool == "시험체 외곽선":
            if canvas is self.canvas:
                if self.outline_points and self.outline_points[-1] == point:
                    return
                self.outline_points.append(point)
                self.preview_piece_outline()
                self.drawing_status.configure(text=f"꼭짓점 {len(self.outline_points)}개 · 우클릭으로 현재 선 마감")
            return
        if tool == "문자":
            value = simpledialog.askstring("문자 넣기", "표시할 문자", parent=self.root)
            if not value:
                return
            annotation = (tool, point, point, value)
        elif self.annotation_start is None:
            self.annotation_start = (canvas, point)
            self.drawing_status.configure(text="끝점을 클릭 · Esc 취소")
            return
        else:
            annotation = (tool, self.annotation_start[1], point, "")
        self.annotation_history.append((canvas, self.annotations[canvas][:]))
        self.annotations[canvas].append(Drawing(annotation))
        self.reset_annotation_tool()
        self.render_annotations(canvas)

    def annotation_motion(self, event):
        canvas = event.widget
        if canvas not in self.annotation_views:
            return
        canvas.delete("drawing_crosshair")
        if (self.manual_cap_draft is None and self.draw_tool.get() in ("선택", "화면 이동")) or self.pan_drag:
            return
        point = self.constrain_point(canvas, self.annotation_point(event))
        ox, oy, scale, vertical = self.annotation_views[canvas]
        px, py = ox + point[0] * scale, oy + point[1] * scale * vertical
        canvas.create_line(0, py, canvas.winfo_width(), py, fill="#7795b6", dash=(4, 4), tags=("drawing_crosshair",))
        canvas.create_line(px, 0, px, canvas.winfo_height(), fill="#7795b6", dash=(4, 4), tags=("drawing_crosshair",))
        canvas.tag_raise("ruler")
        axis, value = ("Y", -point[1]) if canvas is self.canvas else ("Z", point[1])
        coordinate_format = ".0f" if self.snap_drawing.get() and all(float(v).is_integer() for v in point) else ".2f"
        readout = f"X {point[0]:{coordinate_format}}  {axis} {value:{coordinate_format}} mm"
        if self.draw_tool.get() == "시험체 외곽선" and canvas is self.canvas:
            self.preview_piece_outline(point)
        if self.annotation_start and self.annotation_start[0] is canvas:
            canvas.delete("annotation_preview")
            draft = (self.draw_tool.get(), self.annotation_start[1], point, "")
            self.paint_annotation(canvas, draft, "#64748b", ("annotation_preview",))
            if self.draw_tool.get() == "사각형":
                start_x, start_y = self.annotation_start[1]
                readout += f"\n가로 {abs(point[0] - start_x):.2f} × 세로 {abs(point[1] - start_y):.2f} mm"
        self.draw_cursor_readout(canvas, px, py, readout)

    def draw_cursor_readout(self, canvas, px, py, readout):
        item = canvas.create_text(px + 14, py + 14, text=readout, anchor="nw", fill="#18283c",
                                  tags=("drawing_crosshair", "cursor_readout"))
        x1, y1, x2, y2 = canvas.bbox(item)
        dx = max(0, 42 - x1) - max(0, x2 + 8 - canvas.winfo_width())
        dy = max(0, 33 - y1) - max(0, y2 + 8 - canvas.winfo_height())
        canvas.move(item, dx, dy)
        x1, y1, x2, y2 = canvas.bbox(item)
        background = canvas.create_rectangle(x1 - 4, y1 - 3, x2 + 4, y2 + 3, fill="#ffffff", outline="#94a3b8",
                                             tags=("drawing_crosshair",))
        canvas.tag_lower(background, item)
        canvas.tag_raise("ruler")

    def clear_crosshair(self, event):
        event.widget.delete("drawing_crosshair")
        event.widget.delete("annotation_preview")
        if event.widget is self.canvas and self.outline_points:
            self.preview_piece_outline()

    def finish_outline_stroke(self, event):
        if (event.widget is not self.canvas or self.outline_draft is None
                or self.manual_cap_draft is not None or self.draw_tool.get() != "시험체 외곽선"):
            return
        if len(self.outline_points) >= 2:
            notes = self.annotations[self.canvas]
            self.annotation_history.append((self.canvas, notes[:]))
            notes.extend(Drawing(("선", a, b, "")) for a, b in zip(self.outline_points, self.outline_points[1:]))
        self.outline_points.clear()
        self.draw()
        self.drawing_status.configure(text="좌클릭으로 새 선 시작 · 외곽선이 닫히면 적용")
        return "break"

    def preview_piece_outline(self, cursor=None):
        canvas = self.canvas
        canvas.delete("annotation_preview")
        points = [*self.outline_points, cursor] if cursor is not None else self.outline_points
        ox, oy, scale, _ = self.annotation_views[canvas]
        pixels = [(ox + x * scale, oy + y * scale) for x, y in points]
        if len(pixels) >= 2:
            canvas.create_line(*(value for pair in pixels for value in pair), fill="#0f766e", dash=(5, 3),
                               width=2, tags=("annotation_preview",))
            for vertex, end in zip(pixels, pixels[1:]):
                self.draw_slope_angle(canvas, vertex, end, ("annotation_preview",), show_axes=True)
        for x, y in pixels[:len(self.outline_points)]:
            canvas.create_oval(x - 3, y - 3, x + 3, y + 3, fill="#0f766e", outline="",
                               tags=("annotation_preview",))
        canvas.tag_raise("ruler")

    def apply_piece_outline(self):
        if self.outline_draft is None:
            return
        try:
            vertices, consumed = self.outline_vertices()
            outline = PlateOutline.from_polygon(vertices)
        except ValueError as error:
            messagebox.showerror("시험체 외곽선 확인", str(error), parent=self.root)
            return
        self.piece_outline = outline
        source = self.annotations[self.canvas][consumed[0]] if len(consumed) == 1 else None
        self.piece_outline_id = getattr(source, "uid", None) or uuid4().hex
        self.piece_shape.set("직접 그린 외곽선")
        self.finish_outline_draft(apply=True, consumed=consumed)
        self.clear_probes()
        self.draw_tool.set("선택")
        self.reset_annotation_tool()
        self.tabs.select(self.canvas)
        self.fit_view()
        self.drawing_status.configure(text="시험체 적용 완료 · 탐촉자 추가에서 검사 배치 시작")

    def change_butt_thickness(self):
        outline = self.piece_outline
        if outline is None or outline.butt_gap is None or self.outline_draft is not None:
            return
        thickness = simpledialog.askfloat("두께 변경", "목표 모재 두께 (mm)", parent=self.root,
                                          initialvalue=round(outline.maximum_thickness, 4), minvalue=0.01,
                                          maxvalue=1000)
        if thickness is None or not isfinite(thickness):
            return
        try:
            self.piece_outline = outline.with_butt_thickness(thickness)
        except ValueError as error:
            messagebox.showerror("두께 변경", str(error), parent=self.root)
            return
        self.refresh_probe_mounts()
        self.tabs.select(self.canvas)
        self.fit_view()
        self.drawing_status.configure(text=f"모재 두께 {thickness:g} mm 적용")

    def mirror_butt_joint(self):
        if self.outline_draft is not None or self.piece_outline is None:
            messagebox.showinfo("맞대기 대칭 복사", "한쪽 시험체 외곽선을 먼저 닫아 적용하세요.", parent=self.root)
            return
        edge = simpledialog.askstring("개선부 위치", "원본 외곽선의 개선부 쪽을 입력하세요 (왼쪽 / 오른쪽).",
                                      initialvalue="오른쪽" if self.piece_outline.butt_edge == "right" else "왼쪽",
                                      parent=self.root)
        if edge is None:
            return
        edge = edge.strip()
        if edge not in ("왼쪽", "오른쪽"):
            messagebox.showerror("개선부 위치", "왼쪽 또는 오른쪽을 입력하세요.", parent=self.root)
            return
        gap = simpledialog.askfloat("루트 간격", "두 판의 가장 가까운 끝 사이 간격 (mm)",
                                    minvalue=0, initialvalue=self.piece_outline.butt_gap or 0, parent=self.root)
        if gap is None:
            return
        if not isfinite(gap) or gap > 1000000:
            messagebox.showerror("루트 간격", "유효한 루트 간격을 입력하세요.", parent=self.root)
            return
        edge = "right" if edge == "오른쪽" else "left"
        if (gap, edge) != (self.piece_outline.butt_gap, self.piece_outline.butt_edge):
            if (self.piece_outline.manual_outer or self.piece_outline.manual_root) and not messagebox.askyesno(
                    "직접 그린 덧살", "맞대기 배치를 바꾸면 직접 그린 덧살이 자동 윤곽으로 돌아갑니다. 계속할까요?",
                    parent=self.root):
                return
            self.piece_outline = replace(self.piece_outline, butt_gap=gap, butt_edge=edge, manual_outer=(), manual_root=())
        self.manual_cap_draft = None
        for update in self.mount_controls.values():
            update()
        self.fit_view()

    def finish_outline_draft(self, apply, consumed=()):
        self.cancel_annotation_drag()
        saved, history = self.outline_draft
        if not apply and self.saved_side_mounts is not None:
            for probe in self.probes:
                probe[-2].pop("side_mount", None)
            for hardware, mount in self.saved_side_mounts:
                if mount is not None:
                    hardware["side_mount"] = mount
            for update in self.mount_controls.values():
                update()
        self.saved_side_mounts = None
        self.side_placement = None
        if apply:
            notes = [note for index, note in enumerate(self.annotations[self.canvas]) if index not in consumed]
            if notes:
                history.append((self.canvas, saved[:]))
                saved.extend(notes)
        self.annotations[self.canvas] = saved
        self.annotation_history = history
        self.annotation_selection = None
        self.outline_points.clear()
        self.outline_draft = None

    def outline_vertices(self):
        notes = self.annotations[self.canvas]
        saved_lines = [(index, a, b) for index, (kind, a, b, _) in enumerate(notes) if kind == "선"]
        if self.outline_points and not saved_lines:
            return self.outline_points, ()
        if self.outline_points and saved_lines:
            return self.closed_outline_lines(saved_lines + [
                (None, a, b) for a, b in zip(self.outline_points, self.outline_points[1:])
            ])
        groups = [(index, note[3]) for index, note in enumerate(notes)
                  if note[0] == "연결선" and note[3][0] == note[3][-1]]
        if self.annotation_selection and self.annotation_selection[0] is self.canvas:
            selected = self.annotation_selection[1]
            match = next(((index, points) for index, points in groups if index == selected), None)
            if match:
                return match[1], (match[0],)
        rectangles = [(index, note) for index, note in enumerate(notes) if note[0] == "사각형"]
        if self.annotation_selection and self.annotation_selection[0] is self.canvas:
            selected = self.annotation_selection[1]
            if any(index == selected for index, _ in rectangles):
                rectangles = [(index, note) for index, note in rectangles if index == selected]
        if len(groups) == 1 and not rectangles:
            return groups[0][1], (groups[0][0],)
        if len(groups) > 1:
            raise ValueError("시험체로 사용할 닫힌 선 묶음 하나를 선택하세요.")
        if len(rectangles) == 1:
            index, (_, (x1, y1), (x2, y2), _) = rectangles[0]
            return [(x1, y1), (x2, y1), (x2, y2), (x1, y2)], (index,)
        if len(rectangles) > 1:
            raise ValueError("시험체로 쓸 사각형 하나를 선택하세요.")
        return self.closed_outline_lines(saved_lines)

    @staticmethod
    def closed_outline_lines(lines):
        if not lines:
            raise ValueError("외곽 꼭짓점을 지정하거나 사각형 또는 닫힌 선 묶음을 그리세요.")
        index, start, end = lines.pop(0)
        points, consumed = [start, end], [index]
        while lines:
            match = next(((i, left, right) for i, left, right in lines if points[-1] in (left, right)), None)
            if match is None or points[-1] == points[0]:
                raise ValueError("외곽선의 끝점을 서로 연결해 하나의 닫힌 모양으로 만드세요. 1 mm 맞춤을 사용할 수 있습니다.")
            lines.remove(match)
            index, left, right = match
            consumed.append(index)
            points.append(right if left == points[-1] else left)
        if points[-1] != points[0]:
            raise ValueError("마지막 선의 끝점을 첫 선의 시작점에 연결하세요.")
        return points, [index for index in consumed if index is not None]

    def join_annotations(self):
        selection = self.annotation_selection
        if selection is None or self.tabs.select() != str(selection[0]):
            self.drawing_status.configure(text="묶을 선 중 하나를 먼저 선택하세요.")
            return
        canvas, selected = selection
        notes = self.annotations[canvas]
        if notes[selected][0] != "선":
            self.drawing_status.configure(text="연결된 선 중 하나를 선택하세요.")
            return
        remaining = [(index, a, b) for index, (kind, a, b, _) in enumerate(notes) if kind == "선"]
        _, start, end = next(item for item in remaining if item[0] == selected)
        connected, vertices = set(), {start, end}
        edges = {}
        while True:
            additions = [(index, a, b) for index, a, b in remaining
                         if index not in connected and (a in vertices or b in vertices)]
            if not additions:
                break
            for index, a, b in additions:
                connected.add(index)
                vertices.update((a, b))
                edges.setdefault(a, []).append((index, b))
                edges.setdefault(b, []).append((index, a))
        if len(connected) < 2 or any(len(neighbors) > 2 for neighbors in edges.values()):
            self.drawing_status.configure(text="끝점이 이어지고 갈라지지 않는 선 두 개 이상이 필요합니다.")
            return
        points = [next((point for point, neighbors in edges.items() if len(neighbors) == 1), start)]
        used = set()
        while len(used) < len(connected):
            index, endpoint = next(item for item in edges[points[-1]] if item[0] not in used)
            used.add(index)
            points.append(endpoint)
        self.annotation_history.append((canvas, notes[:]))
        insert_at = min(connected)
        notes[:] = [note for index, note in enumerate(notes) if index not in connected]
        notes.insert(insert_at, Drawing(("연결선", points[0], points[-1], tuple(points))))
        self.annotation_selection = (canvas, insert_at)
        self.render_annotations(canvas)
        self.drawing_status.configure(text=f"선 {len(connected)}개를 하나로 묶었습니다.")

    def part_x_limits(self):
        if self.piece_outline:
            members = self.piece_outline.members()
            return members[0].top[0][0], members[-1].top[-1][0]
        edge = self.piece_length.get() / 2
        return -edge, edge

    def top_mount_ranges(self, direction, length, member=None):
        blocked = None
        if self.piece_outline:
            if member is None and self.piece_outline.butt_gap is not None:
                return [span for member in self.piece_outline.members()
                        for span in self.top_mount_ranges(direction, length, member)]
            top = (member or self.piece_outline).top
            outline = self.piece_outline
            if outline.butt_gap is not None and self.show_auto_reinforcement.get():
                if outline.manual_outer:
                    blocked = (outline.manual_outer[0][0], outline.manual_outer[-1][0])
                elif (self.reinforcement_sizes[0] > 0 and outline.butt_gap == 0
                      and all(isclose(y, top[0][1], abs_tol=1e-9) for _, y in top)):
                    blocked = (-2.0, 2.0)
        else:
            left, right = self.part_x_limits()
            top = ((left, 0), (0, 0), (right, -right * self.piece_incline()))
            _, angle, root, gap, upper, _ = self.weld
            if upper > 0:
                toe = gap / 2 + (self.thickness.get() - root) * tan(radians(angle)) + self.cap_overlaps[0]
                blocked = (-toe, toe)
        spans = []
        start = top[0][0]
        previous_slope = None
        for (left, a), (right, b) in zip(top, top[1:]):
            slope = (b - a) / (right - left)
            if previous_slope is not None and not isclose(slope, previous_slope, abs_tol=1e-9):
                spans.append((start, left))
                start = left
            previous_slope = slope
        spans.append((start, top[-1][0]))
        if blocked:
            low, high = blocked
            spans = [(a, b) for left, right in spans
                     for a, b in ((left, min(right, low)), (max(left, high), right)) if a < b]
        return [(left + length, right) if direction > 0 else (left, right - length)
                for left, right in spans if right - left >= length]

    def refresh_probe_mounts(self):
        for update in self.mount_controls.values():
            update()

    def drag_annotation(self, event):
        if not self.annotation_drag or self.annotation_drag[0] is not event.widget:
            return
        canvas, index, (start_x, start_y), original = self.annotation_drag
        x, y = self.annotation_point(event)
        dx, dy = x - start_x, y - start_y
        if self.ortho_drawing.get():
            dx, dy = (dx, 0) if abs(dx) >= abs(dy) else (0, dy)
        kind, (x1, y1), (x2, y2), text = original[index]
        if kind == "연결선":
            text = tuple((x + dx, y + dy) for x, y in text)
        self.annotations[canvas][index] = Drawing((kind, (x1 + dx, y1 + dy), (x2 + dx, y2 + dy), text),
                                                  getattr(original[index], "uid", None))
        self.render_annotations(canvas)

    def finish_annotation_drag(self, event):
        if self.annotation_drag and self.annotation_drag[0] is event.widget:
            canvas, _, _, original = self.annotation_drag
            if self.annotations[canvas] != original:
                self.annotation_history.append((canvas, original))
            self.annotation_drag = None

    def cancel_annotation_drag(self):
        if self.annotation_drag:
            canvas, _, _, original = self.annotation_drag
            self.annotation_drag = None
            self.annotations[canvas][:] = original
            self.render_annotations(canvas)

    def paint_annotation(self, canvas, annotation, color, tags):
        kind, (x1, y1), (x2, y2), value = annotation
        ox, oy, scale, vertical = self.annotation_views[canvas]
        a, b, c, d = ox + x1 * scale, oy + y1 * scale * vertical, ox + x2 * scale, oy + y2 * scale * vertical
        if kind == "사각형":
            canvas.create_rectangle(a, b, c, d, outline=color, width=2, tags=tags)
        elif kind == "원":
            radius = hypot(c - a, d - b)
            canvas.create_oval(a - radius, b - radius, a + radius, b + radius, outline=color, width=2, tags=tags)
        elif kind == "문자":
            canvas.create_text(a, b, text=value, anchor="nw", fill=color, tags=tags)
        elif kind == "연결선":
            coordinates = [pixel for x, y in value for pixel in (ox + x * scale, oy + y * scale * vertical)]
            canvas.create_line(*coordinates, fill=color, width=2, tags=tags)
        else:
            dimension = kind == "거리 치수"
            canvas.create_line(a, b, c, d, fill=color, width=2, arrow="both" if dimension else "none", tags=tags)
            if dimension:
                canvas.create_text((a + c) / 2, (b + d) / 2 - 7, anchor="s",
                                   text=f"{hypot(x2 - x1, y2 - y1):.2f} mm", fill=color, tags=tags)
            elif kind == "선":
                self.draw_slope_angle(canvas, (a, b), (c, d), tags, show_axes=True)

    def render_annotations(self, canvas):
        self.update_resize_button()
        canvas.delete("annotation")
        canvas.delete("auto_reinforcement")
        for index, annotation in enumerate(self.annotations[canvas]):
            color = "#d97706" if self.annotation_selection == (canvas, index) else "#0f4c81"
            self.paint_annotation(canvas, annotation, color, ("annotation", f"annotation_index_{index}"))
        if canvas is self.canvas and self.show_auto_reinforcement.get():
            self.draw_reinforcement(canvas)
        if canvas is self.canvas:
            canvas.delete("side_probe")
            ox, oy, scale, _ = self.annotation_views[canvas]
            self.draw_side_probes(canvas, lambda *vertices: [pixel for x, y in vertices
                                                            for pixel in (ox + x * scale, oy + y * scale)])

    def section_face_records(self):
        notes = self.annotations[self.canvas]
        for index, note in enumerate(notes):
            if not isinstance(note, Drawing):
                notes[index] = note = Drawing(note)
            kind, (x1, y1), (x2, y2), data = note
            if kind == "사각형":
                yield note.uid, ((x1, y1), (x2, y1), (x2, y2), (x1, y2))
            elif kind == "연결선" and data[0] == data[-1]:
                yield note.uid, data[:-1]
        if self.outline_draft is None and self.piece_outline:
            for index, outline in enumerate(self.piece_outline.members()):
                source_id = self.piece_outline_id if index == 0 else f"{self.piece_outline_id}:mirror"
                yield source_id, (*outline.top, *reversed(outline.bottom))

    def section_faces(self):
        return [face for _, face in self.section_face_records()]

    def draw_reinforcement(self, canvas):
        if self.piece_outline and self.piece_outline.butt_gap is not None:
            return
        caps = t_joint_caps(self.section_faces(), *self.reinforcement_sizes)
        ox, oy, scale, _ = self.annotation_views[canvas]
        for label, coordinates in caps:
            color = "#b45309" if label == "외곽 덧살" else "#0369a1"
            pixels = [(ox + x * scale, oy + y * scale) for x, y in coordinates]
            canvas.create_line(*(pixel for point in pixels for pixel in point), width=2, fill=color,
                               tags=("auto_reinforcement",))

    def toggle_reinforcement(self):
        self.tabs.select(self.canvas)
        self.refresh_probe_mounts()
        self.draw()
        if self.canvas.find_withtag("butt_weld_fill"):
            self.drawing_status.configure(text="맞대기 용접부와 덧살을 채웠습니다.")
        elif self.show_auto_reinforcement.get() and not self.canvas.find_withtag("auto_reinforcement"):
            self.drawing_status.configure(text="오른쪽 개선 수직판과 아래 수평판을 가까이 배치하세요.")

    def start_manual_cap(self, field):
        if self.outline_draft is not None or not self.piece_outline or self.piece_outline.butt_gap is None:
            messagebox.showinfo("덧살 직접 그리기", "맞대기 대칭 복사로 두 모재를 배치한 뒤 사용하세요.", parent=self.root)
            return
        self.tabs.select(self.canvas)
        self.reset_annotation_tool()
        self.manual_cap_draft = (field, [])
        self.drawing_status.configure(text="왼쪽 모재 접점부터 오른쪽 접점까지 순서대로 지정하세요. · Esc 취소")
        self.draw()

    def apply_manual_cap(self):
        if self.manual_cap_draft is None:
            return
        field, points = self.manual_cap_draft
        if len(points) < 2 or len(points) > 2000:
            messagebox.showerror("덧살 윤곽 확인", "점을 2~2000개 지정하세요.", parent=self.root)
            return
        if any(abs(value) > 1000000 for point in points for value in point):
            messagebox.showerror("덧살 윤곽 확인", "저장 가능한 mm 좌표 범위를 벗어났습니다.", parent=self.root)
            return
        self.set_manual_cap(field, tuple(points))

    def reset_manual_cap(self, field):
        if self.piece_outline and self.piece_outline.butt_gap is not None:
            self.set_manual_cap(field, ())

    def set_manual_cap(self, field, points):
        outline = replace(self.piece_outline, **{field: points})
        try:
            outline.filled_butt_joint(*self.reinforcement_sizes)
        except ValueError as error:
            messagebox.showerror("덧살 윤곽 확인", str(error), parent=self.root)
            return
        self.piece_outline = outline
        self.manual_cap_draft = None
        self.show_auto_reinforcement.set(True)
        self.toggle_reinforcement()

    def configure_reinforcement(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("자동 덧살 치수")
        dialog.transient(self.root)
        form = ttk.Frame(dialog, padding=12)
        form.pack()
        fields = []
        for row, (label, size) in enumerate(zip(("외곽 덧살 돌출량 (mm)", "루트 덧살 돌출량 (mm)"),
                                                self.reinforcement_sizes)):
            ttk.Label(form, text=label).grid(row=row, column=0, padx=(0, 10), pady=3, sticky="w")
            field = ttk.Entry(form, width=10)
            field.insert(0, f"{size:g}")
            field.grid(row=row, column=1)
            fields.append(field)
        butt = self.piece_outline and self.piece_outline.butt_gap is not None
        hint = ("맞대기에서는 위쪽과 아래쪽으로 돌출됩니다.\n0 mm여도 개선부 사이는 채웁니다." if butt else
                "루트는 접점을 연결한 선에서 왼쪽으로 돌출됩니다.\n0 mm는 해당 덧살을 숨깁니다.")
        ttk.Label(form, text=hint,
                  justify="left").grid(row=2, columnspan=2, sticky="w", pady=6)

        def apply():
            try:
                values = tuple(float(field.get()) for field in fields)
                if not all(0 <= value <= 30 for value in values):
                    raise ValueError
            except ValueError:
                messagebox.showerror("덧살 치수 확인", "돌출량을 0~30 mm 범위로 입력하세요.", parent=dialog)
                return
            if butt:
                try:
                    self.piece_outline.filled_butt_joint(*values)
                except ValueError as error:
                    messagebox.showerror("덧살 치수 확인", str(error), parent=dialog)
                    return
            self.reinforcement_sizes = values
            self.show_auto_reinforcement.set(True)
            self.toggle_reinforcement()
            dialog.destroy()

        ttk.Button(form, text="적용", command=apply).grid(row=3, column=1, sticky="e")
        dialog.bind("<Return>", lambda _event: apply())
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.grab_set()

    def update_resize_button(self):
        editable = False
        if self.annotation_selection:
            canvas, index = self.annotation_selection
            if self.tabs.select() == str(canvas) and 0 <= index < len(self.annotations[canvas]):
                kind, start, end, vertices = self.annotations[canvas][index]
                editable = kind == "사각형" or (kind == "선" and start != end)
                if kind == "연결선":
                    xs, ys = zip(*vertices)
                    editable = min(xs) < max(xs) and min(ys) < max(ys)
        self.resize_button.state(["!disabled" if editable else "disabled"])

    def resize_annotation(self):
        selection = self.annotation_selection
        if selection is None or self.tabs.select() != str(selection[0]):
            self.drawing_status.configure(text="선택 도구로 선, 연결선 또는 사각형을 먼저 선택하세요.")
            return
        canvas, index = selection
        kind, (x1, y1), (x2, y2), vertices = self.annotations[canvas][index]
        if kind not in ("선", "연결선", "사각형"):
            self.drawing_status.configure(text="치수를 조절할 선, 연결선 또는 사각형을 선택하세요.")
            return
        if kind == "연결선":
            xs, ys = zip(*vertices)
            x1, y1, x2, y2 = min(xs), min(ys), max(xs), max(ys)
        line_length = hypot(x2 - x1, y2 - y1)
        if kind == "선" and not line_length:
            self.drawing_status.configure(text="길이가 0인 선은 방향을 정할 수 없습니다.")
            return
        if kind == "연결선" and (x1 == x2 or y1 == y2):
            self.drawing_status.configure(text="가로와 세로 폭이 모두 있는 연결선만 크기를 조절할 수 있습니다.")
            return
        dialog = tk.Toplevel(self.root)
        dialog.title(f"{kind} 치수")
        dialog.transient(self.root)
        form = ttk.Frame(dialog, padding=12)
        form.pack()
        fields = []
        dimensions = (("길이 (mm)", line_length),) if kind == "선" else (
            ("가로 (mm)", abs(x2 - x1)), ("세로 (mm)", abs(y2 - y1)))
        for row, (label, value) in enumerate(dimensions):
            ttk.Label(form, text=label).grid(row=row, column=0, padx=(0, 8), pady=3)
            entry = ttk.Entry(form, width=12)
            entry.insert(0, f"{value:.6g}")
            entry.grid(row=row, column=1)
            fields.append(entry)
        fix_end = tk.BooleanVar(value=False)

        def apply():
            try:
                values = [float(entry.get()) for entry in fields]
                if not all(isfinite(value) and value > 0 for value in values):
                    raise ValueError
            except ValueError:
                messagebox.showerror("치수 확인", "0보다 큰 mm 값을 입력하세요.", parent=dialog)
                return
            if kind == "선":
                ratio = values[0] / line_length
                dx, dy = (x2 - x1) * ratio, (y2 - y1) * ratio
                start, end = ((x2 - dx, y2 - dy), (x2, y2)) if fix_end.get() else ((x1, y1), (x1 + dx, y1 + dy))
            else:
                length, height = values
                x = min(x1, x2)
                direction = self.annotation_views[canvas][3]
                y = min(y1, y2) if direction > 0 else max(y1, y2)
                start, end = (x, y), (x + length, y + direction * height)
            self.annotation_history.append((canvas, self.annotations[canvas][:]))
            data = ""
            if kind == "연결선":
                data = tuple((x + (px - x) * length / (x2 - x1), y + (py - y) * height / (y2 - y1))
                             for px, py in vertices)
                start, end = data[0], data[-1]
            source = self.annotations[canvas][index]
            self.annotations[canvas][index] = Drawing((kind, start, end, data), getattr(source, "uid", None))
            self.render_annotations(canvas)
            dialog.destroy()

        if kind == "선":
            ttk.Checkbutton(form, text="끝점 고정 (해제 시 시작점 고정)", variable=fix_end).grid(
                row=2, columnspan=2, sticky="w", pady=4)
        else:
            ttk.Label(form, text="왼쪽 위 모서리 기준").grid(row=2, columnspan=2, sticky="w", pady=4)
        ttk.Button(form, text="적용", command=apply).grid(row=3, column=1, sticky="e")
        dialog.bind("<Return>", lambda _event: apply())
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.grab_set()
        fields[0].focus_set()

    @staticmethod
    def beveled_corners(corners, selected, run, depth):
        points = []
        for position, (x, y) in enumerate(corners):
            if position != selected:
                points.append((x, y))
                continue
            for ax, ay in (corners[position - 1], corners[(position + 1) % 4]):
                points.append((x + (run if ax > x else -run), y) if ax != x else
                              (x, y + (depth if ay > y else -depth)))
        distinct = []
        for point in points:
            if not distinct or hypot(point[0] - distinct[-1][0], point[1] - distinct[-1][1]) > 1e-8:
                distinct.append(point)
        if hypot(distinct[0][0] - distinct[-1][0], distinct[0][1] - distinct[-1][1]) <= 1e-8:
            distinct.pop()
        return (*distinct, distinct[0])

    def bevel_rectangle(self):
        selection = self.annotation_selection
        if selection is None or self.tabs.select() != str(selection[0]):
            self.drawing_status.configure(text="개선할 사각형을 먼저 선택하세요.")
            return
        canvas, index = selection
        kind, (x1, y1), (x2, y2), vertices = self.annotations[canvas][index]
        if kind == "연결선" and vertices[0] == vertices[-1]:
            xs, ys = zip(*vertices)
            x1, y1, x2, y2 = min(xs), min(ys), max(xs), max(ys)
        elif kind != "사각형":
            self.drawing_status.configure(text="사각형 또는 개선된 사각형을 선택하세요.")
            return
        left, right = sorted((x1, x2))
        vertical = self.annotation_views[canvas][3]
        upper, lower = sorted((y1, y2), reverse=vertical < 0)
        corners = ((left, upper), (right, upper), (right, lower), (left, lower))
        corner_index, mode_index, depth, angle = 1, 0, min(3, abs(y2 - y1) / 2), 30
        if kind == "연결선":
            diagonal = [(a, b) for a, b in zip(vertices, vertices[1:])
                        if not isclose(a[0], b[0], abs_tol=1e-8) and not isclose(a[1], b[1], abs_tol=1e-8)]
            if len(diagonal) != 1:
                self.drawing_status.configure(text="개선면이 하나인 사각형을 선택하세요.")
                return
            a, b = diagonal[0]
            run, depth = abs(a[0] - b[0]), abs(a[1] - b[1])
            width, height = right - left, abs(y2 - y1)
            angle = degrees(atan2(run, depth))
            mode_index = 1 if isclose(run, width) else 2 if isclose(depth, height) else 0
            signature = {tuple(round(value, 7) for value in point) for point in vertices}
            match = next((candidate for candidate in range(4)
                          if {tuple(round(value, 7) for value in point) for point in
                              self.beveled_corners(corners, candidate, run, depth)} == signature), None)
            if match is None:
                self.drawing_status.configure(text="개선면이 하나인 사각형을 선택하세요.")
                return
            corner_index = match
        dialog = tk.Toplevel(self.root)
        dialog.title("사각형 모서리 개선")
        dialog.transient(self.root)
        form = ttk.Frame(dialog, padding=12)
        form.pack()
        ttk.Label(form, text="모서리").grid(row=0, column=0, sticky="w")
        choice = ttk.Combobox(form, values=("왼쪽 위", "오른쪽 위", "오른쪽 아래", "왼쪽 아래"),
                              state="readonly", width=14)
        choice.current(corner_index)
        choice.grid(row=0, column=1)
        ttk.Label(form, text="개선 형태").grid(row=1, column=0, sticky="w")
        mode = ttk.Combobox(form, values=("일반 개선", "칼 개선 · 가로면 랜드 0", "칼 개선 · 세로면 랜드 0"),
                            state="readonly", width=22)
        mode.current(mode_index)
        mode.grid(row=1, column=1)
        fields = []
        for row, (label, default) in enumerate((("개선 깊이 (mm)", depth), ("수직면 기준 각도 (°)", angle)), 2):
            ttk.Label(form, text=label).grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
            entry = ttk.Entry(form, width=12)
            entry.insert(0, f"{default:.12g}")
            entry.grid(row=row, column=1)
            fields.append(entry)

        def change_mode(_event=None):
            fields[0].configure(state="normal" if mode.current() == 0 else "disabled")

        mode.bind("<<ComboboxSelected>>", change_mode)
        change_mode()

        def apply():
            try:
                angle = float(fields[1].get())
                if not 0 < angle < 90:
                    raise ValueError
                gradient = tan(radians(angle))
                width, height = right - left, abs(y2 - y1)
                if mode.current() == 1:
                    run, depth = width, width / gradient
                elif mode.current() == 2:
                    depth, run = height, height * gradient
                else:
                    depth = float(fields[0].get())
                    run = depth * gradient
                if not (0 < depth <= height and 0 < run <= width and (depth < height or run < width)):
                    raise ValueError
            except ValueError:
                messagebox.showerror("개선 치수 확인", "깎은 깊이와 가로 폭이 사각형 안에 들어오도록 값을 조정하세요.", parent=dialog)
                return
            points = self.beveled_corners(corners, choice.current(), run, depth)
            self.annotation_history.append((canvas, self.annotations[canvas][:]))
            source = self.annotations[canvas][index]
            self.annotations[canvas][index] = Drawing(("연결선", points[0], points[-1], points), getattr(source, "uid", None))
            self.render_annotations(canvas)
            dialog.destroy()

        ttk.Button(form, text="적용", command=apply).grid(row=4, column=1, sticky="e", pady=(6, 0))
        dialog.bind("<Return>", lambda _event: apply())
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.grab_set()

    def delete_annotation(self):
        if self.annotation_selection is None:
            return
        canvas, index = self.annotation_selection
        if self.tabs.select() != str(canvas):
            return
        self.annotation_history.append((canvas, self.annotations[canvas][:]))
        del self.annotations[canvas][index]
        self.annotation_selection = None
        self.render_annotations(canvas)

    def undo_annotation(self):
        if self.annotation_history:
            canvas, previous = self.annotation_history.pop()
            self.annotations[canvas][:] = previous
            self.annotation_selection = None
            self.tabs.select(canvas)
            self.render_annotations(canvas)

    def add_probe_type(self, kind):
        self.show_probes.set(True)
        if kind == "TOFD":
            self.add_probe(kind, -45, "송신")
            self.add_probe(kind, 45, "수신")
        else:
            self.add_probe(kind, -40 if len(self.probes) % 2 == 0 else 40)
        self.draw()

    def clear_probes(self):
        for card in self.probe_controls.winfo_children():
            card.destroy()
        self.probes.clear()
        self.mount_controls.clear()
        self.side_placement = None
        self.editing_beamset = None
        self.next_probe = 1

    def add_probe(self, kind, position, role="", saved=None):
        index = self.next_probe
        self.next_probe += 1
        label = saved["label"] if saved else f"{kind} {role or index}"
        card = ttk.LabelFrame(self.probe_controls, text=label, padding=8)
        card.pack(fill="x", pady=(5, 0))
        offset = tk.DoubleVar(value=position)
        enabled = tk.BooleanVar(value=saved["enabled"] if saved else True)
        direction = saved.get("direction", 1 if position < 0 else -1) if saved else (1 if position < 0 else -1)
        front_offset = direction * WEDGE_FRONT
        front_position = tk.DoubleVar(value=position + front_offset)

        def update_probe_position(*_args):
            offset.set(front_position.get() - front_offset)

        front_position.trace_add("write", update_probe_position)
        color = "#a1258b" if direction > 0 else "#087f8c"
        scan_z = tk.DoubleVar(value=saved["scan_z"] if saved else 0)
        beamsets = [] if kind == "TOFD" else [Beamset(55, 55, aperture=1)] if kind == "일반 UT" else [Beamset()]
        if kind == "PA":
            beamsets = [Beamset(start=40)]
        hardware = HARDWARE_DEFAULTS.copy()
        if kind == "PA":
            length, height, width = WEDGE_DIMENSIONS["SA2-N55S"]
            hardware.update(transducer_part="5L64-A2", wedge_part="SA2-N55S", wedge_width=width,
                            wedge_length=length, wedge_height=height)
            if saved is None:
                # Match the 15.88 scan plan profile and the reference beamset preview.
                hardware.update(wedge_length=68.6, wedge_height=43.0, angle=36.0,
                                use_element_origin=True, wedge_x=58.6, wedge_xt=10.0,
                                wedge_z=11.0, reverse_elements=True)
                beamsets = [Beamset(start=40, stop=70, step=1.0,
                                    first_element=11, aperture=32)]
        if saved:
            hardware = saved["hardware"].copy()
            beamsets = saved["beamsets"][:]
        probe = (offset, enabled, color, direction, kind, label, scan_z, hardware, beamsets)
        self.probes.append(probe)

        def remove():
            self.probes.remove(probe)
            self.mount_controls.pop(id(hardware), None)
            card.destroy()
            self.draw()

        row = ttk.Frame(card)
        row.pack(fill="x")
        refresh = None
        ttk.Checkbutton(row, text="빔 표시", variable=enabled, command=self.draw).pack(side="left")
        ttk.Button(row, text="삭제", command=remove).pack(side="right")
        ttk.Button(row, text="설정", command=lambda: self.configure_probe(label, hardware, refresh)).pack(side="right")
        mounting = ttk.Frame(card)
        mounting.pack(fill="x", pady=(3, 0))
        ttk.Button(mounting, text="측면 배치", command=lambda: self.start_side_probe(probe)).pack(side="left")
        ttk.Button(mounting, text="상면 복귀", command=lambda: self.clear_side_mount(hardware)).pack(side="left", padx=4)
        reversed_order = tk.BooleanVar(value=hardware["reverse_elements"])

        def change_element_order():
            hardware["reverse_elements"] = reversed_order.get()
            self.draw()

        ttk.Checkbutton(card, text="역방향 체결 (마지막 소자가 낮은 쪽)", variable=reversed_order,
                        command=change_element_order).pack(anchor="w", pady=(4, 0))
        show_wedge = tk.BooleanVar(value=hardware["show_wedge"])

        def change_wedge_visibility():
            hardware["show_wedge"] = show_wedge.get()
            self.draw()

        ttk.Checkbutton(card, text="웨지 표시", variable=show_wedge,
                        command=change_wedge_visibility).pack(anchor="w")
        position_panel = ttk.Frame(card)
        position_panel.pack(fill="x")

        def refresh_mount_controls():
            for child in position_panel.winfo_children():
                child.destroy()
            mount = hardware.get("side_mount")
            if not mount:
                ranges = self.top_mount_ranges(direction, wedge_profile(hardware).length)
                if not ranges:
                    ttk.Label(position_panel, text="웨지를 놓을 연속 상면이 부족합니다.").pack(anchor="w")
                    return
                current = front_position.get()
                low, high = min(ranges, key=lambda span: abs(current - max(span[0], min(span[1], current))))
                front_position.set(max(low, min(high, current)))
                self.slider(position_panel, "웨지 앞 X (mm)", front_position, low, high,
                            on_change=lambda: self.show_probes.set(True))
                return
            shallow = mount.surface_top + hardware["wedge_length"]
            deep = mount.surface_bottom
            if shallow > deep:
                ttk.Label(position_panel, text="웨지를 놓을 면 길이가 부족합니다.").pack(anchor="w")
                return
            depth = max(shallow, min(deep, mount.depth))
            if depth != mount.depth:
                hardware["side_mount"] = mount.moved(depth, remember=False)
            side_y = tk.DoubleVar(value=-depth)

            def move_side():
                hardware["side_mount"] = hardware["side_mount"].moved(-side_y.get())
                self.show_probes.set(True)

            self.slider(position_panel, "웨지 앞 Y (mm)", side_y, -deep, -shallow, on_change=move_side)

        self.mount_controls[id(hardware)] = refresh_mount_controls
        refresh_mount_controls()
        scan_row = ttk.Frame(card)
        scan_row.pack(fill="x", pady=(4, 0))
        self.probe_field(scan_row, "주사 위치 Z (mm)", scan_z, lambda: (0, self.piece_width.get()))
        if kind != "TOFD":
            beam_panel = ttk.Frame(card)
            beam_panel.pack(fill="x", pady=(5, 0))

            def refresh():
                for child in beam_panel.winfo_children():
                    child.destroy()
                for index, beamset in enumerate(beamsets):
                    caption = f"빔셋 {index + 1} · {beamset.start:g}°–{beamset.stop:g}° · 소자 {beamset.first_element}"
                    beam_row = ttk.Frame(beam_panel)
                    beam_row.pack(fill="x")
                    tk.Label(beam_row, text="■", fg=beamset_color(index, color)).pack(side="left")
                    ttk.Button(beam_row, text=caption, command=lambda i=index: self.configure_beamset(
                        beamsets, i, refresh, hardware)).pack(side="left", fill="x", expand=True)
                ttk.Button(beam_panel, text="+ 빔셋 추가",
                           command=lambda: self.configure_beamset(beamsets, len(beamsets), refresh, hardware)).pack(fill="x")

            refresh()

    def configure_probe(self, name, hardware, refresh_beamsets=None):
        dialog = tk.Toplevel(self.root)
        dialog.title(f"{name} · 탐촉자 설정")
        dialog.transient(self.root)
        form = ttk.Frame(dialog, padding=12)
        form.pack(fill="both", expand=True)
        fields = {}
        preset_row = ttk.Frame(form)
        preset_row.pack(fill="x", pady=(0, 8))
        ttk.Label(preset_row, text="탐촉자 계열").pack(anchor="w")
        families = sorted({probe_family(part) for part in OLYMPUS_PROBES}, key=lambda name: int(name[1:]))
        family_picker = ttk.Combobox(preset_row, state="readonly", width=35, values=("전체", *families))
        family_picker.set(probe_family(hardware["transducer_part"]) or "전체")
        family_picker.pack(fill="x", pady=(3, 6))
        ttk.Label(preset_row, text="탐촉자·웨지 조합").pack(anchor="w")
        preset_picker = ttk.Combobox(preset_row, state="readonly", width=35,
                                     values=tuple(PROBE_WEDGE_PRESETS))
        preset_picker.pack(fill="x", pady=(3, 0))
        for name, (probe, wedge) in PROBE_WEDGE_PRESETS.items():
            if (hardware["transducer_part"], hardware["wedge_part"]) == (probe, wedge):
                preset_picker.set(name)
                break
        sections = (
            ("변환자", (("transducer_part", "품번"), ("frequency", "주파수 (MHz)"),
                      ("elements", "소자 수"), ("pitch", "소자 피치 (mm)"),
                      ("element_width", "소자 폭 (mm)"), ("passive_width", "패시브 폭 (mm)"),
                      ("instrument", "장비 ID"), ("channel", "시작 채널"))),
            ("웨지", (("wedge_part", "품번"), ("velocity", "음속 (mm/µs)"),
                   ("wedge_length", "길이 (mm)"), ("wedge_height", "높이 (mm)"),
                   ("wedge_width", "폭 (mm)"), ("angle", "형상 각도 (°)"),
                   ("wedge_x", "X · 앞면 기준 (mm)"), ("wedge_xt", "Xt · 뒷면 기준 (mm)"),
                   ("wedge_z", "Z · 첫 소자 높이 (mm)"))),
        )
        coordinate_mode = tk.BooleanVar(value=hardware["use_element_origin"])
        coordinate_fields = {}
        section_row = ttk.Frame(form)
        section_row.pack(fill="x", pady=(0, 8))
        for title, rows in sections:
            section = ttk.LabelFrame(section_row, text=title, padding=8)
            section.pack(side="left", fill="both", expand=True, padx=(0, 6))
            section.columnconfigure(1, weight=1)
            for row, (key, label) in enumerate(rows):
                ttk.Label(section, text=label).grid(row=row, column=0, sticky="w", padx=(0, 12), pady=2)
                value = tk.StringVar(value=str(hardware[key]))
                if key == "transducer_part":
                    part_picker = ttk.Combobox(section, textvariable=value, width=27,
                                               values=tuple(sorted(self.transducer_catalog)))
                    part_picker.grid(row=row, column=1, sticky="ew")
                elif key == "wedge_part":
                    wedge_picker = ttk.Combobox(section, textvariable=value, width=15,
                                                values=tuple(WEDGE_DIMENSIONS))
                    wedge_picker.grid(row=row, column=1, sticky="ew")
                else:
                    entry = ttk.Entry(section, textvariable=value)
                    entry.grid(row=row, column=1, sticky="ew")
                    if key in ("wedge_length", "wedge_x", "wedge_xt", "wedge_z"):
                        coordinate_fields[key] = entry
                fields[key] = value
            if title == "변환자":
                ttk.Button(section, text="목록에서 가져오기…",
                           command=lambda: self.import_transducer(dialog, fields, refresh_choices)).grid(
                               row=len(rows), columnspan=2, sticky="e", pady=(6, 0))
            else:
                ttk.Checkbutton(section, text="첫 소자 기준 X·Xt·Z 사용", variable=coordinate_mode).grid(
                    row=len(rows), columnspan=2, sticky="w", pady=(6, 0))

        def refresh_coordinate_mode(*_args):
            enabled = coordinate_mode.get()
            coordinate_fields["wedge_length"].configure(state="readonly" if enabled else "normal")
            for key in ("wedge_x", "wedge_xt", "wedge_z"):
                coordinate_fields[key].configure(state="normal" if enabled else "disabled")
            if enabled:
                try:
                    fields["wedge_length"].set(f'{float(fields["wedge_x"].get()) + float(fields["wedge_xt"].get()):.12g}')
                except ValueError:
                    fields["wedge_length"].set("")

        refresh_coordinate_mode()
        coordinate_mode.trace_add("write", refresh_coordinate_mode)
        for key in ("wedge_x", "wedge_xt"):
            fields[key].trace_add("write", refresh_coordinate_mode)

        def refresh_choices():
            family = family_picker.get()
            part_picker.configure(values=tuple(sorted(name for name, row in self.transducer_catalog.items()
                                                        if family == "전체" or probe_family(row["PartNo"]) == family)))

        def choose_part(_event):
            record = self.transducer_catalog.get(part_picker.get())
            if record:
                self.fill_transducer(fields, record)
                family_picker.set(probe_family(record["PartNo"]) or "전체")
                refresh_family()

        part_picker.bind("<<ComboboxSelected>>", choose_part)

        def choose_wedge(wedge):
            length, height, width = WEDGE_DIMENSIONS[wedge]
            coordinate_mode.set(False)
            values = {"wedge_part": wedge, "wedge_width": width,
                      "wedge_length": length, "wedge_height": height}
            for key, value in values.items():
                fields[key].set(str(value))

        def choose_preset(_event):
            probe, wedge = PROBE_WEDGE_PRESETS[preset_picker.get()]
            self.fill_transducer(fields, self.transducer_catalog[f"Olympus / Evident · {probe}"])
            choose_wedge(wedge)

        def choose_manual_wedge(_event):
            choose_wedge(wedge_picker.get())
            refresh_family()

        def refresh_family(_event=None):
            family = family_picker.get()
            choices = tuple(name for name, (part, _) in PROBE_WEDGE_PRESETS.items()
                            if family == "전체" or probe_family(part) == family)
            preset_picker.configure(values=choices)
            preset_picker.set(next((name for name in choices if PROBE_WEDGE_PRESETS[name] ==
                                    (part_picker.get(), wedge_picker.get())), ""))
            wedge_picker.configure(values=tuple(wedge for wedge in WEDGE_DIMENSIONS
                                                if family == "전체" or wedge.split("-", 1)[0][1:] == family))
            refresh_choices()

        preset_picker.bind("<<ComboboxSelected>>", choose_preset)
        wedge_picker.bind("<<ComboboxSelected>>", choose_manual_wedge)
        family_picker.bind("<<ComboboxSelected>>", refresh_family)
        refresh_family()

        derived = ttk.Label(form)
        derived.pack(anchor="w")

        def update_measurements(*_args):
            try:
                pitch = float(fields["pitch"].get())
                aperture = int(fields["elements"].get()) * pitch
                gap = pitch - float(fields["element_width"].get())
                derived.configure(text=f"총 개구 N×피치 {aperture:.2f} mm   소자 간격 {gap:.2f} mm")
            except ValueError:
                derived.configure(text="소자 수·피치·폭을 입력하세요.")

        for key in ("pitch", "elements", "element_width"):
            fields[key].trace_add("write", update_measurements)
        update_measurements()

        def apply():
            try:
                values = {key: (hardware[key] if not coordinate_mode.get() and key in ("wedge_x", "wedge_xt", "wedge_z")
                                else type(hardware[key])(field.get().strip())) for key, field in fields.items()}
                values["use_element_origin"] = coordinate_mode.get()
                if not (1 <= values["elements"] <= 4096 and 1 <= values["instrument"] <= 4096
                        and 1 <= values["channel"] <= 65536 and 0 < values["frequency"] <= 100
                        and 0 < values["element_width"] <= values["pitch"] <= 100
                        and 0 < values["passive_width"] <= 1000 and 0 < values["wedge_width"] <= 1000
                        and 5 <= values["wedge_length"] <= 1000 and 1 <= values["wedge_height"] <= 500
                        and 0 < values["velocity"] <= 20 and 0 <= values["angle"] < 90):
                    raise ValueError
            except ValueError:
                messagebox.showerror("입력 확인", "수치 범위를 확인하세요. 소자 폭은 피치 이하여야 합니다.", parent=dialog)
                return
            if not valid_element_origin(values):
                messagebox.showerror("웨지 기준 치수 확인", "X·Xt·Z와 경사각에 따라 첫 소자와 마지막 소자가 웨지 안에 들어와야 합니다.", parent=dialog)
                return
            beamsets = next(probe[-1] for probe in self.probes if probe[-2] is hardware)
            count = values["elements"]
            if any(beamset.first_element + beamset.aperture - 1 > count for beamset in beamsets):
                if not messagebox.askyesno("사용 소자 범위 조정", f"기존 빔셋의 일부 소자가 새 탐촉자의 {count}개 범위를 벗어납니다. 범위를 맞춰 함께 적용할까요?", parent=dialog):
                    return
                for index, beamset in enumerate(beamsets):
                    aperture = min(beamset.aperture, count)
                    start = min(beamset.first_element, count - aperture + 1)
                    beamsets[index] = replace(beamset, first_element=start, aperture=aperture)
            hardware.update(values)
            update_mount = self.mount_controls.get(id(hardware))
            if update_mount and hardware.get("side_mount"):
                update_mount()
            if refresh_beamsets:
                refresh_beamsets()
            self.draw()
            dialog.destroy()

        ttk.Label(form, text="웨지 형상은 입력한 외형 치수에 따른 근사 모델입니다.",
                  wraplength=330).pack(anchor="w", pady=(5, 0))
        ttk.Button(form, text="적용", command=apply).pack(anchor="e", pady=(8, 0))
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.grab_set()

    @staticmethod
    def fill_transducer(fields, record):
        for column, key in TRANSDUCER_FIELDS.items():
            if record[column]:
                fields[key].set(record[column])

    def import_transducer(self, parent, fields, refresh_choices):
        columns = TRANSDUCER_COLUMNS
        dialog = tk.Toplevel(parent)
        dialog.title("변환자 목록 가져오기")
        dialog.transient(parent)
        dialog.geometry("790x420")
        dialog.minsize(620, 320)
        toolbar = ttk.Frame(dialog, padding=8)
        toolbar.pack(fill="x")
        filters = []
        for label in ("제조사", "품번"):
            ttk.Label(toolbar, text=label).pack(side="left", padx=(8, 3))
            value = tk.StringVar()
            ttk.Entry(toolbar, textvariable=value, width=17).pack(side="left")
            filters.append(value)
        table_frame = ttk.Frame(dialog, padding=(8, 0))
        table_frame.pack(fill="both", expand=True)
        table = ttk.Treeview(table_frame, columns=columns, show="headings", selectmode="browse")
        for column, label, width in zip(columns,
                ("제조사", "품번", "주파수", "소자 수", "피치", "소자 폭", "패시브 폭"),
                (95, 180, 85, 70, 80, 80, 95)):
            table.heading(column, text=label)
            table.column(column, width=width, minwidth=55)
        scroll = ttk.Scrollbar(table_frame, orient="vertical", command=table.yview)
        table.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        table.pack(side="left", fill="both", expand=True)
        footer = ttk.Frame(dialog, padding=8)
        footer.pack(fill="x")
        status = ttk.Label(footer, text="변환자 CSV 파일을 여세요.")
        status.pack(side="left")
        rows = list(self.transducer_catalog.values())

        def refresh(*_args):
            table.delete(*table.get_children())
            manufacturer, part = (value.get().strip().casefold() for value in filters)
            count = 0
            for index, row in enumerate(rows):
                if manufacturer in row["Manufacturer"].casefold() and part in row["PartNo"].casefold():
                    table.insert("", "end", iid=str(index), values=[row.get(column, "") for column in columns])
                    count += 1
            status.configure(text=f"{count}개 표시 / 전체 {len(rows)}개")

        def load():
            filename = filedialog.askopenfilename(parent=dialog, filetypes=(("CSV", "*.csv"),))
            if not filename:
                return
            try:
                with Path(filename).open(encoding="utf-8-sig", newline="") as stream:
                    reader = csv.DictReader(stream)
                    required = set(columns) - {"Frequency"}
                    if not required.issubset(reader.fieldnames or ()):
                        raise ValueError("필수 열: " + ", ".join(column for column in columns if column in required))
                    loaded = [{column: (row.get(column) or "").strip() for column in columns} for row in reader]
            except (OSError, ValueError, csv.Error) as error:
                messagebox.showerror("CSV 읽기 실패", str(error), parent=dialog)
                return
            rows[:] = loaded
            for row in loaded:
                if row["PartNo"]:
                    self.transducer_catalog[f'{row["Manufacturer"]} · {row["PartNo"]}'] = row
            refresh_choices()
            refresh()

        def close():
            dialog.destroy()
            parent.grab_set()

        def use(_event=None):
            selection = table.selection()
            if not selection:
                return
            self.fill_transducer(fields, rows[int(selection[0])])
            close()

        ttk.Button(toolbar, text="CSV 열기…", command=load).pack(side="left", padx=8)
        ttk.Button(footer, text="선택한 변환자 사용", command=use).pack(side="right")
        for value in filters:
            value.trace_add("write", refresh)
        table.bind("<Double-1>", use)
        dialog.bind("<Return>", use)
        dialog.bind("<Escape>", lambda _event: close())
        dialog.protocol("WM_DELETE_WINDOW", close)
        dialog.grab_set()
        refresh()

    def configure_beamset(self, beamsets, index, refresh, hardware):
        offset, _, color, direction, _, label, *_ = next(probe for probe in self.probes if probe[-1] is beamsets)
        active_color = beamset_color(index, color)
        self.editing_beamset = (beamsets, index)
        dialog = tk.Toplevel(self.root)
        dialog.title(f"{label} · 빔셋 {index + 1}")
        dialog.transient(self.root)
        form = ttk.Frame(dialog, padding=12)
        form.pack(fill="both", expand=True)
        existing = index < len(beamsets)
        count = hardware["elements"]
        current = beamsets[index] if existing else Beamset(aperture=min(32, count))
        order_choices = {"탐촉자 설정 따름": None, "1번이 아래": False, "끝 번호가 아래": True}
        order = tk.StringVar(value=next(name for name, value in order_choices.items()
                                        if value is current.reverse_elements))
        original = beamsets[:]
        values = (current.start, current.stop, current.step, current.first_element, current.aperture,
                  current.entry_offset)
        fields = []
        labels = ("굴절 시작각 (°)", "굴절 종료각 (°)", "각도 간격 (°)", "시작 소자", "사용 소자 수", "수동 입사 오프셋 (mm)")
        for row, (label, value) in enumerate(zip(labels, values)):
            ttk.Label(form, text=label).grid(row=row, column=0, sticky="w", padx=(0, 8), pady=3)
            entry = ttk.Entry(form, width=9)
            entry.insert(0, str(value))
            entry.grid(row=row, column=1)
            fields.append(entry)
        summary = ttk.Label(form)
        summary.grid(row=6, columnspan=2, sticky="w", pady=(8, 0))
        position_label = ttk.Label(form, foreground=active_color)
        position_label.grid(row=7, columnspan=2, sticky="w")
        automatic = tk.BooleanVar(value=current.use_refraction)
        preview = tk.Canvas(form, width=340, height=46, background="#f1f5f9", highlightthickness=0)
        preview.grid(row=8, columnspan=2, sticky="ew", pady=(4, 0))

        def read_values():
            start, stop, step = (float(field.get()) for field in fields[:3])
            first, aperture = (int(field.get()) for field in fields[3:5])
            entry_offset = float(fields[5].get())
            if not (0 <= start <= stop <= 80 and 0.1 <= step <= 80
                    and first >= 1 and aperture >= 1 and first + aperture - 1 <= count
                    and -22 <= entry_offset <= 0):
                raise ValueError
            return Beamset(start, stop, step, first, aperture, entry_offset, automatic.get(), order_choices[order.get()])

        def redraw(_event=None):
            preview.delete("all")
            try:
                beamset = read_values()
            except ValueError:
                summary.configure(text=f"각도와 소자 범위를 확인하세요. 전체 소자 {count}개")
                return
            beamsets[index:index + 1] = [beamset]
            self.draw()
            reversed_order = element_order(beamset, hardware["reverse_elements"])
            first, aperture = beamset.first_element, beamset.aperture
            last = first + aperture - 1
            used = (aperture - 1) * hardware["pitch"] + hardware["element_width"]
            summary.configure(text=f"빔 {len(beamset.angles())}개 · 사용 개구 {used:.2f} mm")
            incline = self.piece_incline()
            rays = list(probe_rays(offset.get(), direction, label.split()[0], color, self.thickness.get(), incline,
                                   self.piece_length.get() / 2, beamsets=[beamset], pitch=hardware["pitch"],
                                   element_count=count, wedge_speed=hardware["velocity"], part_speed=self.shear.get(),
                                   reverse_elements=reversed_order, wedge=wedge_profile(hardware), caps=self.ray_caps(),
                                   outline=self.filled_butt_outline() or self.piece_outline))
            entry_x = [path[1][0] for _, path in rays]
            if entry_x:
                position_label.configure(text=f"■ 입사 X {min(entry_x):.2f} ~ {max(entry_x):.2f} mm")
            else:
                position_label.configure(text="■ 웨지 접촉면을 통과하는 빔 없음")
            if automatic.get():
                slope = -incline if offset.get() > 0 else 0
                incident_angles = [vectors[2] for angle in beamset.angles()
                                   if (vectors := interface_vectors(angle, direction, slope, hardware["velocity"], self.shear.get()))]
                if incident_angles:
                    position_label.configure(text=position_label.cget("text") +
                                             f"\n입사각 {min(incident_angles):.2f}° ~ {max(incident_angles):.2f}° (면 법선 기준)")
            unit = 320 / count
            preview.create_rectangle(10, 5, 330, 27, fill="#cbd5e1", outline="")
            left, right = (count - last, count - first + 1) if reversed_order else (first - 1, last)
            preview.create_rectangle(10 + left * unit, 5, 10 + right * unit, 27,
                                     fill="#2563eb", outline="")
            if unit >= 3:
                for element in range(1, count):
                    x = 10 + element * unit
                    preview.create_line(x, 5, x, 27, fill="#f1f5f9")
            preview.create_text(10, 38, text=str(count if reversed_order else 1), anchor="w")
            preview.create_text(330, 38, text=str(1 if reversed_order else count), anchor="e")

        drag_offset = None

        def element_at(pixel):
            element = max(1, min(count, floor((pixel - 10) * count / 320) + 1))
            reversed_order = order_choices[order.get()]
            if reversed_order is None:
                reversed_order = hardware["reverse_elements"]
            return count + 1 - element if reversed_order else element

        def move_aperture(element):
            try:
                aperture = int(fields[4].get())
            except ValueError:
                return
            if not 1 <= aperture <= count:
                return
            first = max(1, min(element, count - aperture + 1))
            fields[3].delete(0, "end")
            fields[3].insert(0, str(first))
            redraw()

        def press_preview(event):
            nonlocal drag_offset
            drag_offset = None
            if not (10 <= event.x <= 330 and 5 <= event.y <= 27):
                return
            element = element_at(event.x)
            try:
                first, aperture = (int(field.get()) for field in fields[3:5])
            except ValueError:
                return
            drag_offset = element - first if first <= element < first + aperture else 0
            move_aperture(element - drag_offset)

        def drag_preview(event):
            if drag_offset is not None:
                move_aperture(element_at(event.x) - drag_offset)

        preview.configure(cursor="hand2")
        preview.bind("<Button-1>", press_preview)
        preview.bind("<B1-Motion>", drag_preview)
        ttk.Label(form, text="소자를 클릭하거나 파란 구간을 끌어 이동").grid(
            row=9, columnspan=2, sticky="w")
        def change_mode():
            fields[5].configure(state="disabled" if automatic.get() else "normal")
            redraw()

        ttk.Checkbutton(form, text="음속으로 입사각·입사점 계산", variable=automatic, command=change_mode).grid(
            row=10, columnspan=2, sticky="w")
        ttk.Label(form, text="이 빔셋의 소자 순서").grid(row=11, column=0, sticky="w", pady=(5, 0))
        order_picker = ttk.Combobox(form, textvariable=order, values=tuple(order_choices), state="readonly", width=17)
        order_picker.grid(row=11, column=1, sticky="e", pady=(5, 0))
        order_picker.bind("<<ComboboxSelected>>", redraw)
        for entry in fields:
            entry.bind("<KeyRelease>", redraw)
        change_mode()

        def close_with_changes():
            self.editing_beamset = None
            refresh()
            self.draw()
            dialog.destroy()

        def apply():
            try:
                beamset = read_values()
            except ValueError:
                messagebox.showerror("입력 확인", f"각도 0~80°, 간격 0.1~80°, 소자 1~{count}번, 입사 위치 오프셋 -22~0 mm 범위로 입력하세요.", parent=dialog)
                return
            beamsets[index:index + 1] = [beamset]
            close_with_changes()

        def remove():
            del beamsets[index]
            close_with_changes()

        def cancel():
            self.editing_beamset = None
            beamsets[:] = original
            self.draw()
            dialog.destroy()

        ttk.Button(form, text="적용", command=apply).grid(row=12, column=1, pady=(8, 0))
        if existing:
            ttk.Button(form, text="삭제", command=remove).grid(row=12, column=0, pady=(8, 0))
        ttk.Button(form, text="취소", command=cancel).grid(row=13, column=1, pady=(4, 0))
        dialog.bind("<Return>", lambda _event: apply())
        dialog.bind("<Escape>", lambda _event: cancel())
        dialog.protocol("WM_DELETE_WINDOW", cancel)
        dialog.grab_set()

    def start_side_probe(self, probe):
        self.tabs.select(self.canvas)
        self.side_placement = probe
        self.drawing_status.configure(text=f"{probe[5]} · 수직판의 왼쪽 또는 오른쪽 면을 클릭")

    def clear_side_mount(self, hardware):
        self.show_probes.set(True)
        hardware.pop("side_mount", None)
        self.mount_controls[id(hardware)]()
        self.side_placement = None
        self.draw()

    def place_side_probe(self, event):
        probe = self.side_placement
        hardware = probe[-2]
        ox, oy, scale, _ = self.annotation_views[self.canvas]
        x, depth = (event.x - ox) / scale, (event.y - oy) / scale
        candidates = []
        for source_id, face in self.section_face_records():
            xs, ys = zip(*face)
            if max(ys) - min(ys) <= max(xs) - min(xs):
                continue
            for (edge_x, a), (other_x, b) in zip(face, (*face[1:], face[0])):
                if not isclose(edge_x, other_x, abs_tol=1e-7):
                    continue
                if abs(edge_x - x) * scale <= 12 and min(a, b) <= depth <= max(a, b):
                    inward = 1 if edge_x == min(xs) else -1
                    candidates.append((abs(edge_x - x), edge_x, min(a, b), max(a, b), inward, source_id, face))
        if not candidates:
            self.drawing_status.configure(text="수직판 외곽의 수직선 가까이를 클릭하세요.")
            return
        _, edge_x, top, bottom, inward, source_id, face = min(candidates, key=lambda item: item[0])
        if depth - hardware["wedge_length"] < top or depth > bottom:
            self.drawing_status.configure(text="웨지 전체가 닿도록 수직면에서 더 아래쪽을 선택하세요.")
            return
        direction = probe[3]
        try:
            mount = SideMount.attach(face, edge_x, depth, direction, inward, top, bottom, source_id)
        except ValueError as error:
            self.drawing_status.configure(text=f"측면 형상 확인: {error}")
            return
        hardware["side_mount"] = mount
        self.show_probes.set(True)
        self.mount_controls[id(hardware)]()
        self.side_placement = None
        self.draw()
        self.drawing_status.configure(text=f"{probe[5]} · 수직면 배치 완료")

    @staticmethod
    def draw_probe_mount(canvas, points, local, wedge, hardware, label, tags=()):
        body = wedge.transducer_outline(hardware["pitch"], hardware["elements"])
        canvas.create_polygon(*points(*(local(*point) for point in body)),
                              fill="#645fa8", outline="#343454", tags=(*tags, "transducer_body"))
        if hardware["transducer_part"] == "5L64-A2" and hardware["wedge_part"].startswith("SA2-N55S"):
            reversed_mount = hardware["reverse_elements"]
            inner, outer = (body[3], body[2]) if reversed_mount else (body[0], body[1])
            dx, dy = outer[0] - inner[0], outer[1] - inner[1]
            cable_end = (outer[0] + 2.5 * dx, outer[1] + 2.5 * dy)
            canvas.create_line(*points(local(*outer), local(*cable_end)), fill="#334155", width=3,
                               capstyle="round", tags=(*tags, "probe_cable"))
            label += " · 역방향 (4·2번 홀)" if reversed_mount else " · 정방향 (1·3번 홀)"
        canvas.create_text(*points(local(0, -wedge.height - 5)), text=label, fill="#18283c",
                           tags=(*tags, "probe_label"))

    def draw_side_probes(self, canvas, points):
        if not self.show_probes.get():
            return
        records = dict(self.section_face_records())
        faces = list(records.values())
        rows = {-1: 0, 1: 0}
        for _, enabled, color, direction, kind, label, _, hardware, beamsets in self.probes:
            mount = hardware.get("side_mount")
            if mount is None:
                continue
            saved_face = face_signature(mount.vertices())
            if mount.source_id is None:
                source_id = next((key for key, face in records.items() if face_signature(face) == saved_face), None)
                if source_id is None:
                    continue
                mount = replace(mount, source_id=source_id)
                hardware["side_mount"] = mount
            face = records.get(mount.source_id)
            if face is None:
                continue
            if face_signature(face) != saved_face:
                try:
                    updated = mount.follow(face, hardware["wedge_length"])
                except ValueError:
                    updated = None
                if updated is None:
                    continue
                hardware["side_mount"] = mount = updated
                self.mount_controls[id(hardware)]()
            if mount.surface_bottom - mount.surface_top < hardware["wedge_length"]:
                continue
            wedge = wedge_profile(hardware)
            position = -direction * WEDGE_FRONT
            member = tuple(mount.point(*point) for point in (*mount.outline.top, *reversed(mount.outline.bottom)))
            joint = None
            joint_level = None
            if self.show_probe_index.get() or (self.show_auto_reinforcement.get() and kind != "TOFD"):
                for plate in faces:
                    if (weld := t_joint_caps([member, plate], *self.reinforcement_sizes, fill_boundary=True)):
                        joint_level = min(depth for _, depth in plate)
                        if self.show_auto_reinforcement.get() and kind != "TOFD":
                            joint = (member, weld, plate), max(depth for _, depth in plate)
                        break

            def local(u, v):
                return mount.point(position + direction * u, v)

            if hardware["show_wedge"]:
                canvas.create_polygon(*points(*(local(*point) for point in wedge.outline())),
                                      fill="#a9a5de", outline="#343454", tags=("side_probe", "wedge_body"))
                self.draw_probe_mount(canvas, points, local, wedge, hardware, label, ("side_probe",))
            if enabled.get() and hardware["show_wedge"]:
                for beam_color, ray in probe_rays(position, direction, kind, color, self.thickness.get(), 0,
                                                   self.piece_length.get() / 2, beamsets=beamsets,
                                                   pitch=hardware["pitch"], element_count=hardware["elements"],
                                                   wedge_speed=hardware["velocity"], part_speed=self.shear.get(),
                                                   reverse_elements=hardware["reverse_elements"], wedge=wedge,
                                                   outline=mount.outline):
                    path = [mount.point(*point) for point in ray]
                    if joint and len(path) >= 3:
                        traced = joined_beam_path(path[1], path[2], *joint)
                        if len(traced) > 1:
                            path = [path[0], *traced]
                    canvas.create_line(*points(*path), fill=beam_color,
                                       tags=("side_probe", "side_probe_beam"))
            if self.show_probe_index.get():
                front_x, front_y = points((mount.x, mount.depth))
                datum = joint_level if joint_level is not None else 0
                _, datum_y = points((mount.x, datum))
                exterior = -mount.inward
                dimension_x = front_x + exterior * (24 + rows[exterior] * 33)
                rows[exterior] += 1
                tags = ("side_probe", "wedge_distance")
                for py in (front_y, datum_y):
                    canvas.create_line(front_x, py, dimension_x + exterior * 3, py, fill=color,
                                       dash=(2, 3), tags=tags)
                canvas.create_line(dimension_x, front_y, dimension_x, datum_y, fill=color,
                                   arrow="both", tags=tags)
                basis = "용접 중심–웨지 앞" if joint_level is not None else "Y=0–웨지 앞"
                canvas.create_text(dimension_x + exterior * 6, (front_y + datum_y) / 2,
                                   anchor="w" if exterior > 0 else "e", fill=color,
                                   text=f"{label} {basis} {abs(mount.depth - datum):.2f} mm", tags=tags)

    def probe_field(self, parent, axis, value, limits):
        ttk.Label(parent, text=axis).pack(side="left", padx=(0, 3))
        text = tk.StringVar()
        entry = ttk.Entry(parent, textvariable=text, width=7, justify="right")
        entry.pack(side="left", padx=(0, 6))

        def restore(*_args):
            text.set(f"{value.get():.2f}")

        def apply(_event):
            try:
                number = float(text.get())
            except ValueError:
                number = float("nan")
            low, high = limits()
            if low <= number <= high:
                value.set(number)
                self.draw()
            else:
                entry.bell()
                restore()

        restore()
        value.trace_add("write", restore)
        entry.bind("<Return>", apply)
        entry.bind("<FocusOut>", apply)
        entry.bind("<Escape>", lambda _event: restore())

    def piece_incline(self):
        shape = self.piece_shape.get()
        if shape == "사용자 지정":
            return tan(radians(self.custom_slope_angle))
        return 0

    def configure_piece(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("시험체 설정")
        dialog.transient(self.root)
        dialog.resizable(False, False)
        form = ttk.Frame(dialog, padding=14)
        form.pack(fill="both", expand=True)
        geometry = ttk.LabelFrame(form, text="형상", padding=8)
        geometry.pack(fill="x")
        shape = tk.StringVar(value=self.piece_shape.get())
        modes = ttk.Frame(geometry)
        modes.pack(fill="x")
        choices = ("평판", "사용자 지정")
        if self.piece_outline:
            choices += ("직접 그린 외곽선",)
        for label in choices:
            ttk.Radiobutton(modes, text=label, variable=shape, value=label).pack(side="left", padx=(0, 12))
        slope_row = ttk.Frame(geometry)
        slope_row.pack(fill="x", pady=(6, 0))
        ttk.Label(slope_row, text="오른쪽 판 경사각 (°)").pack(side="left")
        slope = ttk.Entry(slope_row, width=10)
        slope.pack(side="right")
        displayed_angle = f"{self.custom_slope_angle:.2f}"
        slope.insert(0, displayed_angle)

        def update_slope_state(*_args):
            slope.configure(state="normal" if shape.get() == "사용자 지정" else "disabled")
            outline = self.piece_outline if shape.get() == "직접 그린 외곽선" else None
            editable = (outline is None or (outline.butt_gap is not None and self.outline_draft is None
                                            and not (outline.manual_outer or outline.manual_root)))
            entry = entries[3]
            entry.configure(state="normal")
            entry.delete(0, "end")
            thickness = outline.maximum_thickness if outline else self.thickness.get()
            entry.insert(0, f"{thickness:.12g}")
            entry.configure(state="normal" if editable else "readonly")
            length_entry = entries[5]
            length_entry.configure(state="normal")
            length_entry.delete(0, "end")
            length = outline.overall_length if outline else self.piece_length.get()
            length_entry.insert(0, f"{length:.12g}")
            if outline and (outline.butt_gap is None or self.outline_draft is not None):
                length_entry.configure(state="readonly")

        entries = []
        for title, fields in (
            ("재질", (("재질명", self.material), ("종파 음속 (mm/µs)", self.compression),
                      ("횡파 음속 (mm/µs)", self.shear))),
            ("시험체 치수", (("두께 (mm)", self.thickness), ("폭 (mm)", self.piece_width),
                           ("전체 길이 (mm)", self.piece_length), ("인덱스 오프셋 (mm)", self.index_offset))),
        ):
            section = ttk.LabelFrame(form, text=title, padding=8)
            section.pack(fill="x", pady=(8, 0))
            section.columnconfigure(1, weight=1)
            for row, (label, value) in enumerate(fields):
                ttk.Label(section, text=label, width=22).grid(row=row, column=0, sticky="w", pady=3)
                entry = ttk.Entry(section)
                entry.insert(0, str(value.get()))
                entry.grid(row=row, column=1, sticky="ew")
                entries.append(entry)

        shape.trace_add("write", update_slope_state)
        update_slope_state()

        def apply():
            material = entries[0].get().strip()
            outline = self.piece_outline if shape.get() == "직접 그린 외곽선" else None
            try:
                compression, shear, thickness, width, length, offset = (float(entry.get()) for entry in entries[1:])
                valid_thickness = (isclose(thickness, outline.maximum_thickness, rel_tol=1e-10)
                                   or 0.01 <= thickness <= 1000) if outline else 5 <= thickness <= 30
                valid_length = (outline and isclose(length, outline.overall_length, rel_tol=1e-10)) or 160 <= length <= 1000
                if not (material and 0 < shear <= compression <= 20 and valid_length
                        and valid_thickness and 0 < width <= 10000 and abs(offset) <= length / 2):
                    raise ValueError
            except ValueError:
                thickness_range = "0.01~1000" if outline else "5~30"
                messagebox.showerror("입력 확인", f"재질명, 음속(0 초과, 종파 ≥ 횡파, 최대 20), 길이(160~1000), 두께({thickness_range}), 폭(0 초과~10000), 오프셋(±길이의 절반)을 확인하세요.", parent=dialog)
                return
            if outline:
                try:
                    if not isclose(length, outline.overall_length, rel_tol=1e-10):
                        outline = outline.with_butt_length(length)
                    if not isclose(thickness, outline.maximum_thickness, rel_tol=1e-10):
                        outline = outline.with_butt_thickness(thickness)
                    if outline.manual_outer or outline.manual_root:
                        outline.filled_butt_joint(*self.reinforcement_sizes)
                except ValueError as error:
                    messagebox.showerror("시험체 치수 변경", str(error), parent=dialog)
                    return
            if shape.get() == "사용자 지정":
                try:
                    entered_angle = slope.get().strip()
                    angle = self.custom_slope_angle if entered_angle == displayed_angle else float(entered_angle)
                    if not -20 <= angle <= 20:
                        raise ValueError
                except ValueError:
                    messagebox.showerror("경사각 확인", "오른쪽 판 경사각을 -20°~20°로 입력하세요. 양수는 위로 올라갑니다.", parent=dialog)
                    return
                self.custom_slope_angle = angle
            self.piece_shape.set(shape.get())
            self.piece_outline = outline
            if outline is None:
                self.piece_outline_id = None
                self.manual_cap_draft = None
                self.thickness.set(thickness)
            self.material.set(material)
            self.compression.set(compression)
            self.shear.set(shear)
            if 160 <= length <= 1000:
                self.piece_length.set(length)
            self.piece_width.set(width)
            for *_, scan_z, _hardware, _beamsets in self.probes:
                if scan_z.get() > width:
                    scan_z.set(width)
            self.index_offset.set(offset)
            for update in self.mount_controls.values():
                update()
            self.fit_view()
            dialog.destroy()

        ttk.Label(form, text="폭은 단면 밖 방향의 치수입니다. 횡파 음속은 자동 굴절에 적용됩니다.", wraplength=350).pack(anchor="w", pady=(8, 0))
        ttk.Button(form, text="적용", command=apply).pack(anchor="e", pady=(8, 0))
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.grab_set()

    def configure_weld(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("용접부 설정")
        dialog.transient(self.root)
        footer = ttk.Frame(dialog, padding=(12, 6, 12, 10))
        footer.pack(side="bottom", fill="x")
        form = ttk.Frame(dialog, padding=12)
        form.pack(side="left", fill="y")
        preview = tk.Canvas(dialog, background="#f8fafc", highlightthickness=0)
        preview.pack(side="right", fill="both", expand=True, padx=(0, 12), pady=12)
        inputs = []
        for label, value in zip(("HAZ 폭 (mm)", "베벨 각도 (°)", "루트 높이 (mm)",
                                 "루트 간격 (mm)", "상부 캡 높이 (mm)", "하부 캡 높이 (mm)",
                                 "상부 캡 오버랩 (mm)", "하부 캡 오버랩 (mm)"),
                                (*self.weld, *self.cap_overlaps)):
            ttk.Label(form, text=label).pack(anchor="w")
            entry = ttk.Entry(form, width=18)
            entry.insert(0, str(value))
            entry.pack(anchor="w", pady=(0, 7))
            inputs.append(entry)
        cap_options = [tk.BooleanVar(value=enabled) for enabled in self.beams_in_caps]
        for label, variable in zip(("상부 캡까지 빔 진행", "하부 캡까지 빔 진행"), cap_options):
            ttk.Checkbutton(form, text=label, variable=variable).pack(anchor="w")

        def read_values():
            values = tuple(float(entry.get()) for entry in inputs)
            haz, angle, root, gap, upper, lower, upper_overlap, lower_overlap = values
            if not (0 <= haz <= 30 and 0 <= angle <= 60 and 0 <= root <= 5
                    and 0 <= gap <= 20 and 0 <= upper <= 10 and 0 <= lower <= 10
                    and 0 <= upper_overlap <= 20 and 0 <= lower_overlap <= 20):
                raise ValueError
            return values[:6], values[6:]

        def redraw(_event=None):
            preview.delete("all")
            try:
                values, overlaps = read_values()
            except ValueError:
                preview.create_text(12, 12, anchor="nw", text="치수 입력값을 확인하세요.")
                return
            thickness = self.thickness.get()
            width, height = preview.winfo_width(), preview.winfo_height()
            scale = max(1, min((width - 32) / 110, (height - 32) / 54))

            def points(*coordinates):
                return [pixel for x, y in coordinates for pixel in
                        (width / 2 + x * scale, height / 2 + (y - thickness / 2) * scale)]

            preview.create_rectangle(*points((-55, 0), (55, thickness)), fill="#fff", outline="#64748b")
            self.draw_weld(preview, points, lambda _x: 0, thickness, values, overlaps)

        def apply():
            try:
                self.weld, self.cap_overlaps = read_values()
            except ValueError:
                messagebox.showerror("입력 확인", "HAZ 0~30, 각도 0~60, 루트 높이 0~5, 간격 0~20, 캡 높이 0~10, 캡 오버랩 0~20 범위로 입력하세요.", parent=dialog)
                return
            self.beams_in_caps = tuple(option.get() for option in cap_options)
            self.refresh_probe_mounts()
            self.draw()
            dialog.destroy()

        for entry in inputs:
            entry.bind("<KeyRelease>", redraw)
        preview.bind("<Configure>", redraw)
        redraw()
        ttk.Button(footer, text="적용", command=apply).pack(side="right")
        ttk.Button(footer, text="취소", command=dialog.destroy).pack(side="right", padx=(0, 8))
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.update_idletasks()
        minimum_height = form.winfo_reqheight() + footer.winfo_reqheight()
        dialog.minsize(580, minimum_height)
        dialog.geometry(f"760x{max(480, minimum_height)}")
        dialog.grab_set()

    def ray_caps(self):
        thickness = self.thickness.get()
        _, angle, root, gap, upper, lower = self.weld
        top_overlap, bottom_overlap = self.cap_overlaps
        half_gap = gap / 2
        lip = half_gap + (thickness - root) * tan(radians(angle))
        return ((lip + top_overlap, 0, -upper) if upper and self.beams_in_caps[0] else None,
                (half_gap + bottom_overlap, thickness, lower) if lower and self.beams_in_caps[1] else None)

    def filled_butt_outline(self):
        outline = self.piece_outline
        if outline and outline.butt_gap is not None and self.show_auto_reinforcement.get():
            return outline.filled_butt_joint(*self.reinforcement_sizes)
        return None

    @staticmethod
    def draw_weld(canvas, points, surface, thickness, values, cap_overlaps=(2.0, 2.0)):
        haz, angle, root, gap, upper, lower = values
        top_overlap, bottom_overlap = cap_overlaps
        shoulder_depth = thickness - root
        half_gap = gap / 2
        lip = half_gap + shoulder_depth * tan(radians(angle))

        def section(half_top, half_bottom):
            return [(-half_top, 0), (half_top, surface(half_top)),
                    (half_bottom, surface(half_bottom) + shoulder_depth),
                    (half_bottom, surface(half_bottom) + thickness),
                    (-half_bottom, thickness), (-half_bottom, shoulder_depth)]

        if haz:
            canvas.create_polygon(*points(*section(lip + haz, half_gap + haz)), fill="#fef3c7", outline="")
        canvas.create_polygon(*points(*section(lip, half_gap)), fill="#dbeafe", outline="#475569")
        for x in (-lip - haz, lip + haz):
            if haz:
                canvas.create_text(*points((x, surface(x) - 4)), text="HAZ", fill="#334155")
        for half_span, depth, cap in ((lip + top_overlap, 0, -upper), (half_gap + bottom_overlap, thickness, lower)):
            if cap:
                arc = [(x, surface(x) + depth + cap * (1 - (x / half_span) ** 2))
                       for x in (half_span * step / 12 for step in range(-12, 13))]
                canvas.create_polygon(*points(*arc, (0, depth)), fill="#dbeafe", outline="#475569")

    def slider(self, parent, title, variable, low, high, on_change=None):
        row = ttk.Frame(parent)
        row.pack(fill="x", pady=(6, 0))
        ttk.Label(row, text=title).pack(side="left")
        value_text = tk.StringVar(value=f"{variable.get():.2f}")
        entry = ttk.Entry(row, textvariable=value_text, width=8, justify="right")
        entry.pack(side="right")

        def restore():
            value_text.set(f"{variable.get():.2f}")

        def redraw(_value=None):
            if on_change:
                on_change()
            self.draw()

        def apply(_event):
            try:
                value = float(value_text.get())
            except ValueError:
                value = variable.get()
            if low <= value <= high:
                variable.set(value)
                redraw()
            else:
                entry.bell()
            restore()

        trace = variable.trace_add("write", lambda *_args: restore())
        entry.bind("<Destroy>", lambda _event: variable.trace_remove("write", trace))
        entry.bind("<Return>", apply)
        entry.bind("<FocusOut>", apply)
        entry.bind("<Escape>", lambda _event: restore())

        ttk.Scale(parent, variable=variable, from_=low, to=high, command=redraw).pack(fill="x")

    def project_data(self):
        piece = {name: getattr(self, name).get() for name in (
            "piece_shape", "piece_length", "piece_width", "thickness", "material", "compression", "shear", "index_offset")}
        piece["custom_slope_angle"] = self.custom_slope_angle
        piece["outline"] = asdict(self.piece_outline) if self.piece_outline else None
        piece["outline_id"] = self.piece_outline_id
        def encode_notes(notes):
            return [(*note, getattr(note, "uid", None)) for note in notes]
        probes = []
        for offset, enabled, _, direction, kind, label, scan_z, hardware, beamsets in self.probes:
            settings = hardware.copy()
            if settings.get("side_mount"):
                settings["side_mount"] = asdict(settings["side_mount"])
            probes.append(dict(kind=kind, label=label, position=offset.get(), direction=direction, enabled=enabled.get(),
                               scan_z=scan_z.get(), hardware=settings, beamsets=[asdict(beamset) for beamset in beamsets]))
        draft = None
        section = self.annotations[self.canvas]
        if self.outline_draft is not None:
            original_mounts = {id(hardware): mount for hardware, mount in self.saved_side_mounts or ()}
            draft = {"notes": encode_notes(section), "vertices": self.outline_points[:], "tool": self.draw_tool.get(),
                     "start": self.annotation_start[1] if self.annotation_start and self.annotation_start[0] is self.canvas else None,
                     "original_mounts": [asdict(mount) if (mount := original_mounts.get(id(probe[-2]))) else None
                                         for probe in self.probes]}
            section = self.outline_draft[0]
        return {"format": "ultrasonic-workbench", "version": 1, "piece": piece, "weld": self.weld,
                "cap_overlaps": self.cap_overlaps,
                "beams_in_caps": self.beams_in_caps, "show_auto_reinforcement": self.show_auto_reinforcement.get(),
                "reinforcement_sizes": self.reinforcement_sizes, "show_probe_index": self.show_probe_index.get(),
                "probes": probes, "next_probe": self.next_probe, "section": encode_notes(section),
                "plan": encode_notes(self.annotations[self.plan]), "draft": draft,
                "report_metadata": self.report_metadata.copy()}

    @staticmethod
    def decode_project(data):
        def require(test):
            if not test:
                raise ValueError("프로젝트 설정의 필드 또는 값 범위가 올바르지 않습니다.")

        def number(value, low=-1000000, high=1000000):
            require(type(value) in (float, int) and low <= value <= high)
            return value

        def integer(value, low, high):
            require(type(value) is int and low <= value <= high)
            return value

        def flag(value):
            require(type(value) is bool)
            return value

        def point(values):
            x, y = values
            return number(x), number(y)

        def outline(value):
            if value is None:
                return None
            top, bottom = tuple(map(point, value["top"])), tuple(map(point, value["bottom"]))
            require(2 <= len(top) <= 2000 and 2 <= len(bottom) <= 2000)
            require(top[0][0] == bottom[0][0] and top[-1][0] == bottom[-1][0])
            require(all(b[0] > a[0] for chain in (top, bottom) for a, b in zip(chain, chain[1:])))
            require(all(PlateOutline.height(bottom, x) >= PlateOutline.height(top, x) for x, _ in (*top, *bottom)))
            gap = value.get("butt_gap")
            edge = value.get("butt_edge", "right")
            require(edge in ("left", "right"))
            if gap is not None:
                number(gap, 0, 1000000)
            manual_outer = tuple(map(point, value.get("manual_outer", ())))
            manual_root = tuple(map(point, value.get("manual_root", ())))
            require(len(manual_outer) <= 2000 and len(manual_root) <= 2000)
            result = PlateOutline(top, bottom, gap, edge, manual_outer, manual_root)
            if manual_outer or manual_root:
                require(gap is not None)
            return result

        def mount(value):
            if value is None:
                return None
            x, depth = number(value["x"]), number(value["depth"])
            top, bottom = number(value["surface_top"]), number(value["surface_bottom"])
            tangent, inward = value["tangent"], value["inward"]
            require(tangent in (-1, 1) and inward in (-1, 1) and top <= depth <= bottom)
            shape = outline(value["outline"])
            require(shape is not None)
            source_id = value.get("source_id")
            require(source_id is None or isinstance(source_id, str) and bool(source_id))
            station = value.get("station")
            if station is not None:
                number(station, 0, 2000000)
            return SideMount(x, depth, tangent, inward, shape, top, bottom, source_id, station)

        def notes(values):
            result = []
            require(isinstance(values, list) and len(values) <= 10000)
            for entry in values:
                kind, a, b, content, *identity = entry
                require(len(identity) <= 1)
                uid = identity[0] if identity else None
                require(uid is None or isinstance(uid, str) and bool(uid))
                require(kind in ("선", "사각형", "원", "문자", "거리 치수", "연결선"))
                if kind == "연결선":
                    require(2 <= len(content) <= 2000)
                    content = tuple(map(point, content))
                else:
                    require(isinstance(content, str))
                result.append(Drawing((kind, point(a), point(b), content), uid))
            return result

        require(data["format"] == "ultrasonic-workbench" and data["version"] == 1)
        piece = data["piece"].copy()
        require(piece["piece_shape"] in ("평판", "경사 단면", "사용자 지정", "직접 그린 외곽선"))
        require(isinstance(piece["material"], str) and bool(piece["material"].strip()))
        number(piece["piece_length"], 160, 1000)
        number(piece["piece_width"], .000001, 10000)
        number(piece["thickness"], 5, 30)
        number(piece["compression"], .000001, 20)
        number(piece["shear"], .000001, piece["compression"])
        number(piece["index_offset"], -piece["piece_length"] / 2, piece["piece_length"] / 2)
        number(piece["custom_slope_angle"], -20, 20)
        piece["outline"] = outline(piece["outline"])
        outline_id = piece.get("outline_id")
        require(outline_id is None or isinstance(outline_id, str) and bool(outline_id))
        piece["outline_id"] = (outline_id or uuid4().hex) if piece["outline"] is not None else None
        require((piece["piece_shape"] == "직접 그린 외곽선") == (piece["outline"] is not None))
        probes = []
        require(isinstance(data["probes"], list) and len(data["probes"]) <= 256)
        for saved in data["probes"]:
            probe = saved.copy()
            require(probe["kind"] in PROBE_KINDS and isinstance(probe["label"], str))
            position = number(probe["position"])
            direction = probe.get("direction", 1 if position < 0 else -1)
            require(type(direction) is int and direction in (-1, 1))
            probe["direction"] = direction
            flag(probe["enabled"])
            number(probe["scan_z"], 0, piece["piece_width"])
            hardware = probe["hardware"].copy()
            for name in ("show_wedge", "use_element_origin", "wedge_x", "wedge_xt", "wedge_z"):
                hardware.setdefault(name, HARDWARE_DEFAULTS[name])
            for name, default in HARDWARE_DEFAULTS.items():
                value = hardware[name]
                if type(default) is bool:
                    flag(value)
                elif type(default) is int:
                    integer(value, 1, 65536 if name == "channel" else 4096)
                elif type(default) is float:
                    number(value, 0 if name in ("angle", "wedge_xt") else .000001, 89.999999 if name == "angle" else 1000)
                else:
                    require(isinstance(value, str))
            require(hardware["element_width"] <= hardware["pitch"])
            require(valid_element_origin(hardware))
            if hardware["use_element_origin"]:
                hardware["wedge_length"] = hardware["wedge_x"] + hardware["wedge_xt"]
            if hardware.get("side_mount"):
                hardware["side_mount"] = mount(hardware["side_mount"])
            probe["hardware"] = hardware
            beamsets = []
            require(len(probe["beamsets"]) <= 256)
            for record in probe["beamsets"]:
                beam = Beamset(**record)
                number(beam.start, 0, 80)
                number(beam.stop, beam.start, 80)
                number(beam.step, .1, 80)
                integer(beam.first_element, 1, hardware["elements"])
                integer(beam.aperture, 1, hardware["elements"] - beam.first_element + 1)
                number(beam.entry_offset, -22, 0)
                flag(beam.use_refraction)
                require(beam.reverse_elements is None or type(beam.reverse_elements) is bool)
                beamsets.append(beam)
            probe["beamsets"] = beamsets
            probes.append(probe)
        raw_overlaps = data.get("cap_overlaps", (2.0, 2.0))
        require(len(data["weld"]) == 6 and len(raw_overlaps) == 2
                and len(data["reinforcement_sizes"]) == 2 and len(data["beams_in_caps"]) == 2)
        caps = tuple(flag(value) for value in data["beams_in_caps"])
        weld = tuple(number(value, 0, limit) for value, limit in zip(data["weld"], (30, 60, 5, 20, 10, 10)))
        cap_overlaps = tuple(number(value, 0, 20) for value in raw_overlaps)
        sizes = tuple(number(value, 0, 30) for value in data["reinforcement_sizes"])
        if piece["outline"] and (piece["outline"].manual_outer or piece["outline"].manual_root):
            piece["outline"].filled_butt_joint(*sizes)
        metadata = data.get("report_metadata", {})
        require(isinstance(metadata, dict) and all(isinstance(value, str) and len(value) <= 500
                                                  for value in metadata.values()))
        draft = data["draft"]
        if draft is not None:
            require(draft["tool"] in DRAW_TOOLS and len(draft["original_mounts"]) == len(probes))
            draft = {"notes": notes(draft["notes"]), "vertices": list(map(point, draft["vertices"])),
                     "tool": draft["tool"], "start": None if draft["start"] is None else point(draft["start"]),
                     "original_mounts": [mount(value) for value in draft["original_mounts"]]}
        return dict(data, piece=piece, probes=probes, weld=weld, cap_overlaps=cap_overlaps,
                    beams_in_caps=caps, reinforcement_sizes=sizes,
                    next_probe=integer(data["next_probe"], len(probes) + 1, 1000000),
                    show_auto_reinforcement=flag(data["show_auto_reinforcement"]),
                    show_probe_index=flag(data["show_probe_index"]), section=notes(data["section"]),
                    plan=notes(data["plan"]), draft=draft, report_metadata=metadata)

    def restore_project(self, data):
        self.manual_cap_draft = None
        self.show_probes.set(True)
        piece = data["piece"]
        if piece["piece_shape"] == "경사 단면":
            piece = dict(piece, piece_shape="사용자 지정", custom_slope_angle=degrees(atan2(0.095, 1)))
        self.reset_annotation_tool()
        self.annotation_selection = self.side_placement = None
        self.outline_draft = self.saved_side_mounts = None
        self.outline_points = []
        for name in ("piece_shape", "piece_length", "piece_width", "thickness", "material", "compression", "shear", "index_offset"):
            getattr(self, name).set(piece[name])
        self.piece_outline = piece["outline"]
        self.piece_outline_id = piece["outline_id"]
        self.custom_slope_angle = piece["custom_slope_angle"]
        self.weld, self.beams_in_caps = data["weld"], data["beams_in_caps"]
        self.cap_overlaps = tuple(data.get("cap_overlaps", (2.0, 2.0)))
        self.reinforcement_sizes = data["reinforcement_sizes"]
        self.report_metadata = data["report_metadata"].copy()
        self.show_auto_reinforcement.set(data["show_auto_reinforcement"])
        self.show_probe_index.set(data["show_probe_index"])
        self.clear_probes()
        for probe in data["probes"]:
            self.add_probe(probe["kind"], probe["position"], saved=probe)
        self.next_probe = data["next_probe"]
        self.annotations[self.canvas] = data["section"][:]
        self.annotations[self.plan] = data["plan"][:]
        self.annotation_history = []
        self.draw_tool.set("선택")
        self.tabs.select(self.canvas)
        self.root.update_idletasks()
        if draft := data["draft"]:
            self.outline_draft = (self.annotations[self.canvas], [])
            self.annotations[self.canvas] = draft["notes"][:]
            self.outline_points = draft["vertices"][:]
            self.saved_side_mounts = [(probe[-2], value) for probe, value in zip(self.probes, draft["original_mounts"])]
            self.draw_tool.set(draft["tool"])
            if draft["start"] is not None:
                self.annotation_start = (self.canvas, draft["start"])
        for view in self.view_zoom:
            self.view_zoom[view] = 1.0
        for view in self.view_pan:
            self.view_pan[view] = (0, 0)
        self.draw()
        self.drawing_status.configure(text="작성 중인 도면 복원됨" if data["draft"] else "프로젝트를 열었습니다.")

    def save_project(self, save_as=False):
        path = self.project_path
        if path is None or save_as:
            filename = filedialog.asksaveasfilename(parent=self.root, defaultextension=".utwork.json", filetypes=PROJECT_FILE_TYPES)
            if not filename:
                return False
            path = Path(filename)
        temporary = None
        try:
            data = self.project_data()
            with NamedTemporaryFile(mode="w", encoding="utf-8", dir=path.parent, delete=False) as stream:
                temporary = Path(stream.name)
                json.dump(data, stream, ensure_ascii=False, indent=2, allow_nan=False)
            temporary.replace(path)
        except (OSError, ValueError) as error:
            if temporary is not None:
                try:
                    temporary.unlink(missing_ok=True)
                except OSError:
                    pass
            messagebox.showerror("저장 실패", str(error), parent=self.root)
            return False
        self.project_path, self.saved_project = path, data
        self.drawing_status.configure(text=f"저장됨 · {path.name}")
        return True

    def can_replace_project(self):
        if self.project_data() == self.saved_project:
            return True
        choice = messagebox.askyesnocancel("변경 내용 저장", "현재 프로젝트의 변경 내용을 저장할까요?", parent=self.root)
        return self.save_project() if choice else choice is False

    def new_default_project(self):
        if self.can_replace_project():
            self.restore_project(self.decode_project(json.loads(self.default_project_json)))
            self.project_path = None
            self.saved_project = self.project_data()
            self.drawing_status.configure(text="기본 용접 단면으로 돌아왔습니다.")

    def open_project(self):
        filename = filedialog.askopenfilename(parent=self.root, filetypes=PROJECT_FILE_TYPES)
        if not filename:
            return
        path = Path(filename)
        try:
            data = self.decode_project(json.loads(path.read_text(encoding="utf-8-sig")))
        except (OSError, ValueError, TypeError, KeyError, AttributeError, RecursionError) as error:
            messagebox.showerror("프로젝트 열기 실패", str(error), parent=self.root)
            return
        previous_save = self.saved_project
        if self.can_replace_project():
            if self.project_path == path and self.saved_project is not previous_save:
                return
            self.restore_project(data)
            self.project_path = path
            self.saved_project = self.project_data()

    def close_project(self):
        if self.can_replace_project():
            self.root.destroy()

    def new_a10_10t_project(self):
        if not self.can_replace_project():
            return
        hardware = dict(HARDWARE_DEFAULTS, transducer_part="5L16-A10", elements=16, element_width=0.6,
                        wedge_part="SA10-N55S 5L16", velocity=2.33, angle=36.1, wedge_width=23.0,
                        wedge_length=23.02, wedge_height=14.22, use_element_origin=True,
                        wedge_x=20.33, wedge_xt=2.69, wedge_z=6.95)
        probes = [
            {"kind": "PA", "label": "PA 좌측", "position": -15.51724 - WEDGE_FRONT, "scan_z": 0.0,
             "enabled": True, "hardware": hardware.copy(),
             "beamsets": [Beamset(40, 70, 1, first_element=1, aperture=16)]},
            {"kind": "PA", "label": "PA 우측", "position": 15.51724 + WEDGE_FRONT, "scan_z": 0.0,
             "enabled": True, "hardware": hardware.copy(),
             "beamsets": [Beamset(40, 70, 1, first_element=1, aperture=16)]},
        ]
        data = {"piece": {"piece_shape": "평판", "piece_length": 200.0, "piece_width": 100.0,
                          "thickness": 10.00388, "material": "Steel 1020", "compression": 5.89, "shear": 3.24,
                          "index_offset": 0.0, "custom_slope_angle": 0.0, "outline": None, "outline_id": None},
                "weld": (5.0, 30.0, 2.0, 2.0, 2.0, 2.0), "cap_overlaps": (5.0, 5.0),
                "beams_in_caps": (False, False),
                "show_auto_reinforcement": False, "reinforcement_sizes": (2.0, 2.0), "show_probe_index": True,
                "probes": probes, "next_probe": 3, "section": [], "plan": [], "draft": None,
                "report_metadata": {"project": "A10 10T", "instrument": "Olympus OmniScan MX2",
                                    "focus": "BeamTool 기록: 초점거리 5 mm / Gate 시작·길이·Gate 2 길이 각 5 mm",
                                    "exam_volume": "양쪽 검사 계획 (±15.52 mm 대칭 배치) / 커버리지 근거 미입력",
                                    "remarks": "A10 10T 양측 대칭 배치 재현. 실제 초점·게이트 및 루트 1st leg 커버리지 확인 필요."}}
        self.restore_project(data)
        self.project_path = self.saved_project = None
        self.drawing_status.configure(text="A10 10T · 양측 대칭 스캔 플랜 적용")

    def configure_report(self):
        if self.outline_draft is not None:
            messagebox.showinfo("검토서 출력", "작성 중인 시험체를 적용하거나 취소한 뒤 출력하세요.", parent=self.root)
            return
        def export(dialog, metadata):
            filename = filedialog.asksaveasfilename(parent=dialog, defaultextension=".html",
                                                    initialfile="PAUT-검토서.html",
                                                    filetypes=(("인쇄용 HTML", "*.html"),))
            if not filename:
                return
            path = Path(filename)
            try:
                path.write_text(self.review_html(metadata), encoding="utf-8")
            except (OSError, ValueError) as error:
                messagebox.showerror("검토서 출력 실패", str(error), parent=dialog)
                return
            self.report_metadata = metadata
            dialog.destroy()
            if not webbrowser.open(path.resolve().as_uri()):
                messagebox.showinfo("검토서 저장됨", f"브라우저에서 이 파일을 열어 인쇄하세요.\n{path}", parent=self.root)

        self.metadata_dialog("PAUT 검토서 출력", REPORT_FIELDS,
                             "시험체·빔셋과 저장된 장비 설정을 가져옵니다. 빈 칸은 미확인으로 표시합니다.",
                             "HTML 저장 및 열기", export, choices={"language": REPORT_LANGUAGES})

    def configure_instrument(self):
        def apply(dialog, metadata):
            self.report_metadata = metadata
            self.drawing_status.configure(text="장비 설정 적용됨 · 프로젝트 저장 시 함께 보관")
            dialog.destroy()

        self.metadata_dialog("장비 설정", INSTRUMENT_FIELDS,
                             "실제 장비에서 확인한 값을 입력하세요. 이 값은 검토서 기록에 사용됩니다.", "적용", apply,
                             choices={"instrument": INSTRUMENT_PRESETS})

    def metadata_dialog(self, title, field_definitions, intro, button_label, callback, choices=None):
        dialog = tk.Toplevel(self.root)
        dialog.title(title)
        dialog.transient(self.root)
        form = ttk.Frame(dialog, padding=14)
        form.pack(fill="both", expand=True)
        form.columnconfigure(1, weight=1)
        ttk.Label(form, text=intro, wraplength=540).grid(row=0, columnspan=2, sticky="w", pady=(0, 8))
        fields = {}
        for row, (key, label) in enumerate(field_definitions, 1):
            initial = self.report_metadata.get(key, "")
            if key == "language" and initial not in REPORT_LANGUAGES:
                initial = REPORT_LANGUAGES[0]
            value = tk.StringVar(value=initial)
            ttk.Label(form, text=label).grid(row=row, column=0, sticky="w", padx=(0, 10), pady=3)
            control = (ttk.Combobox(form, textvariable=value, width=45, values=choices[key],
                                    state="readonly" if key == "language" else "normal")
                       if choices and key in choices else ttk.Entry(form, textvariable=value, width=45))
            control.grid(row=row, column=1, sticky="ew")
            fields[key] = value

        def commit():
            entered = {key: value.get().strip() for key, value in fields.items()}
            if any(len(value) > 500 for value in entered.values()):
                messagebox.showerror("입력 확인", "각 입력은 500자 이내로 작성하세요.", parent=dialog)
                return
            metadata = {key: value for key, value in self.report_metadata.items() if key not in fields}
            metadata.update({key: value for key, value in entered.items() if value})
            callback(dialog, metadata)

        ttk.Button(form, text=button_label, command=commit).grid(row=len(fields) + 1, column=1, sticky="e", pady=(10, 0))
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.grab_set()

    def review_html(self, metadata):
        selection = self.annotation_selection
        try:
            self.annotation_selection = None
            self.draw(report=True)
            return render_review_sheet(self.project_data(), metadata,
                                       section_svg(self.canvas, metadata.get("language", "한국어")))
        finally:
            self.annotation_selection = selection
            self.draw()

    def open_workspace(self):
        filename = filedialog.askopenfilename(
            parent=self.root,
            filetypes=(("BeamTool 8 워크스페이스", "*.ebwk"), ("모든 파일", "*.*")),
        )
        if not filename:
            return
        path = Path(filename)
        try:
            data = read_workspace(path)
            project = beamtool_workspace_project(path)
        except (OSError, ValueError, ElementTree.ParseError) as error:
            messagebox.showerror("설정 파일 읽기 실패", str(error), parent=self.root)
            return
        self.settings.configure(state="normal")
        self.settings.delete("1.0", "end")
        self.settings.insert("1.0", f"{path.name}\n\n" + json.dumps(data, indent=2, ensure_ascii=False))
        self.settings.configure(state="disabled")
        if self.can_replace_project():
            self.restore_project(project)
            self.project_path = self.saved_project = None
            self.drawing_status.configure(
                text=f"BeamTool 파일 불러옴 · {path.name} (탐촉자 {len(project['probes'])}개)"
            )
        else:
            self.tabs.select(self.settings)

    def change_zoom(self, factor):
        view = self.active_drawing_view()
        if view is not None:
            self.zoom_view(view, factor)

    def active_drawing_view(self):
        selected = self.tabs.select()
        return next((view for view in self.view_zoom if str(view) == selected), None)

    def redraw_view(self, view):
        if view is self.canvas:
            self.draw()
        elif view is self.plan:
            self.draw_plan()
        else:
            self.draw_scene()

    def zoom_view(self, view, factor):
        self.view_zoom[view] = max(0.2, min(4.0, self.view_zoom[view] * factor))
        self.redraw_view(view)

    def fit_view(self):
        view = self.active_drawing_view()
        if view is None:
            return
        self.view_zoom[view] = 1.0
        if view in self.view_pan:
            self.view_pan[view] = (0, 0)
        self.redraw_view(view)

    def start_orbit(self, event):
        self.drag_origin = (event.x, event.y)

    def scene_wheel(self, event):
        steps = (1 if event.num == 4 else -1) if event.num in (4, 5) else event.delta / 120
        self.zoom_view(self.scene, 1.2 ** steps)
        return "break"

    def side_view(self):
        self.yaw = self.pitch = 0
        self.tabs.select(self.scene)
        self.draw_scene()

    def orbit(self, event):
        if self.drag_origin is None:
            return
        x, y = self.drag_origin
        self.yaw += radians((event.x - x) * 0.6)
        self.pitch += radians((event.y - y) * 0.6)
        self.drag_origin = (event.x, event.y)
        self.draw_scene()

    def draw_scene(self, _event=None):
        canvas = self.scene
        canvas.delete("all")
        width, height = canvas.winfo_width(), canvas.winfo_height()
        if min(width, height) < 100:
            return
        edge, span = self.piece_length.get() / 2, self.piece_width.get()
        outline = self.piece_outline
        left_x, right_x = self.part_x_limits()
        thickness = self.thickness.get()
        incline = self.piece_incline()
        reach = max((abs(probe[0].get()) + probe[-2]["wedge_length"] for probe in self.probes), default=0)
        height_limit = max((probe[-2]["wedge_height"] for probe in self.probes), default=32)
        extent = hypot(max(abs(left_x), abs(right_x), reach), span / 2,
                       height_limit + 15 + edge * abs(incline) +
                       (max(abs(y) for _, y in (*outline.top, *outline.bottom)) if outline else 0))
        scale = (min(width, height) - 70) / (2 * extent) * self.view_zoom[canvas]
        cy, sy = cos(self.yaw), sin(self.yaw)
        cp, sp = cos(self.pitch), sin(self.pitch)

        def project(x, depth, z):
            z -= span / 2
            depth -= thickness / 2
            across = cy * x - sy * z
            away = sy * x + cy * z
            return width / 2 + across * scale, height / 2 + (depth * cp - away * sp) * scale

        def line(vertices, **style):
            canvas.create_line(*(pixel for vertex in vertices for pixel in project(*vertex)), **style)

        def surface(x):
            return PlateOutline.height(outline.member_at(x).top, x) if outline else -incline * max(0, x)

        filled_butt = self.filled_butt_outline()
        if outline:
            for member in (*outline.members(), *((filled_butt,) if filled_butt else ())):
                boundary = (*member.top, *reversed(member.bottom), member.top[0])
                for z in (0, span):
                    line([(x, depth, z) for x, depth in boundary], fill="#475569")
                for x, depth in boundary[:-1]:
                    line([(x, depth, z) for z in (0, span)], fill="#64748b")
        else:
            for depth in (0, thickness):
                for z in (0, span):
                    line([(x, surface(x) + depth, z) for x in (-edge, 0, edge)], fill="#475569")
                for x in (-edge, 0, edge):
                    line([(x, surface(x) + depth, z) for z in (0, span)], fill="#64748b")
            for x in (-edge, edge):
                for z in (0, span):
                    line([(x, surface(x) + depth, z) for depth in (0, thickness)], fill="#475569")

        _, angle, root, gap, upper_cap, lower_cap = self.weld
        shoulder = thickness - root
        half_gap = gap / 2
        lip = half_gap + shoulder * tan(radians(angle))
        weld_color = "#2563eb"
        for side in (() if outline else (-1, 1)):
            bevel = ((side * lip, surface(side * lip)),
                     (side * half_gap, surface(side * half_gap) + shoulder),
                     (side * half_gap, surface(side * half_gap) + thickness))
            for z in (0, span):
                line([(x, depth, z) for x, depth in bevel], fill=weld_color, width=2,
                     tags=("weld_side",))
            for x, depth in dict.fromkeys(bevel):
                line([(x, depth, z) for z in (0, span)], fill=weld_color, dash=(4, 3),
                     tags=("weld_edge",))

        top_overlap, bottom_overlap = self.cap_overlaps
        for half_span, depth, cap in ((lip + top_overlap, 0, -upper_cap), (half_gap + bottom_overlap, thickness, lower_cap)):
            if cap and not outline:
                for z in (0, span):
                    line([(x, surface(x) + depth + cap * (1 - (x / half_span) ** 2), z)
                          for x in (half_span * step / 12 for step in range(-12, 13))],
                         fill=weld_color, tags=("weld_side",))
        if gap and not outline:
            left = project(-half_gap, surface(-half_gap) + thickness, 0)
            right = project(half_gap, surface(half_gap) + thickness, 0)
            if abs(right[0] - left[0]) >= 1:
                y = max(left[1], right[1]) + 15
                for px, py in (left, right):
                    canvas.create_line(px, py, px, y + 3, fill=weld_color, tags=("root_gap",))
                canvas.create_line(left[0], y, right[0], y, fill=weld_color, arrow="both", tags=("root_gap",))
                canvas.create_text((left[0] + right[0]) / 2, y + 4, anchor="n", fill=weld_color,
                                   text=f"루트 간격 {gap:.2f} mm", tags=("root_gap",))

        for offset, enabled, color, direction, kind, label, scan_z, hardware, beamsets in self.visible_probes():
            if hardware.get("side_mount"):
                continue
            x = offset.get()
            near_z = min(scan_z.get(), span)
            far_z = min(near_z + hardware["wedge_width"], span)
            center_z = (near_z + far_z) / 2
            wedge = wedge_profile(hardware)
            if hardware["show_wedge"]:
                for profile, tag in ((wedge.outline(), "wedge_body"),
                                     (wedge.transducer_outline(hardware["pitch"], hardware["elements"]), "transducer_body")):
                    vertices = [(x + direction * u, depth) for u, depth in (*profile, profile[0])]
                    for z in (near_z, far_z):
                        line([(px, surface(px) + depth, z) for px, depth in vertices], fill=color, tags=(tag,))
                    for px, depth in vertices[:-1]:
                        line([(px, surface(px) + depth, z) for z in (near_z, far_z)], fill=color, tags=(tag,))
                canvas.create_text(*project(x, surface(x) - wedge.height - 5, center_z), text=label,
                                   fill="#18283c", tags=("probe_label",))
            if enabled.get() and hardware["show_wedge"]:
                for ray_color, ray in probe_rays(x, direction, kind, color, thickness, incline, edge,
                                                  representative=True, beamsets=beamsets, pitch=hardware["pitch"],
                                                  element_count=hardware["elements"], wedge_speed=hardware["velocity"],
                                                  part_speed=self.shear.get(), reverse_elements=hardware["reverse_elements"],
                                                  wedge=wedge, caps=self.ray_caps(), outline=filled_butt or outline):
                    line([(px, depth, center_z) for px, depth in ray], fill=ray_color, width=2, tags=("scene_beam",))
        canvas.create_text(12, 12, text="드래그 회전 · 휠 확대/축소 · 예시 빔", anchor="nw", fill="#334155")

    def draw_plan(self, _event=None):
        canvas = self.plan
        canvas.delete("all")
        width, height = canvas.winfo_width(), canvas.winfo_height()
        if width < 100 or height < 100:
            return
        left_x, right_x = self.part_x_limits()
        length, span = 2 * max(abs(left_x), abs(right_x)), self.piece_width.get()
        scale = min((width - 90) / length, (height - 72) / span) * self.view_zoom[canvas]
        pan_x, pan_y = self.view_pan[canvas]
        center, bottom = (width + 36) / 2 + pan_x, (height + 18 + span * scale) / 2 + pan_y
        self.annotation_views[canvas] = (center, bottom, scale, -1)

        def x(mm):
            return center + mm * scale

        def z(mm):
            return bottom - mm * scale

        left, right = x(left_x), x(right_x)
        top = z(span)
        filled_butt = self.filled_butt_outline()
        if self.piece_outline:
            if filled_butt:
                canvas.create_rectangle(left, top, right, bottom, fill="#f6d6a8", outline="#9a6327")
            for member in self.piece_outline.members():
                canvas.create_rectangle(x(member.top[0][0]), top, x(member.top[-1][0]), bottom,
                                        fill="#fff", outline="#475569")
        else:
            canvas.create_rectangle(left, top, right, bottom, fill="#fff", outline="#475569")
        _, angle, root, gap, _, _ = self.weld
        lip = gap / 2 + (self.thickness.get() - root) * tan(radians(angle))
        if not self.piece_outline:
            canvas.create_rectangle(x(-lip), top, x(lip), bottom, fill="#dbeafe", outline="#64748b")
        canvas.create_line(center, top, center, bottom, fill="#64748b", dash=(5, 4))
        offset = self.index_offset.get()
        if offset:
            canvas.create_line(x(offset), top, x(offset), bottom, fill="#2563eb", dash=(3, 3))
        incline = self.piece_incline()
        for probe_offset, enabled, color, direction, kind, label, scan_z, hardware, beamsets in self.visible_probes():
            if hardware.get("side_mount"):
                continue
            near_z = min(scan_z.get(), span)
            far_z = min(near_z + hardware["wedge_width"], span)
            base_y, body_top = z(near_z), z(far_z)
            scan_y = (base_y + body_top) / 2
            position = probe_offset.get()
            wedge = wedge_profile(hardware)
            if hardware["show_wedge"]:
                tail, nose = sorted((x(position + direction * wedge.rear), x(position + direction * WEDGE_FRONT)))
                canvas.create_rectangle(tail, body_top, nose, base_y,
                                        fill="#dcd9f2", outline=color, tags=("plan_probe", "wedge_body"))
                canvas.create_text((tail + nose) / 2, body_top - 8,
                                   text=label, anchor="s", fill="#18283c", tags=("plan_probe", "probe_label"))
            if enabled.get() and hardware["show_wedge"]:
                lane_y = scan_y - direction * min(7, (base_y - body_top) / 4)
                for beam_color, ray in probe_rays(position, direction, kind, color,
                                                   self.thickness.get(), incline, length / 2,
                                                   representative=True, beamsets=beamsets, pitch=hardware["pitch"],
                                                   element_count=hardware["elements"], wedge_speed=hardware["velocity"],
                                                   part_speed=self.shear.get(), reverse_elements=hardware["reverse_elements"],
                                                   wedge=wedge, caps=self.ray_caps(), outline=filled_butt or self.piece_outline):
                    entry, next_x = x(ray[1][0]), x(ray[2][0])
                    canvas.create_line(entry, lane_y, next_x, lane_y,
                                       fill=beam_color, width=2, arrow="last" if len(ray) == 3 else "none",
                                       tags=("plan_beam",))
                    canvas.create_oval(entry - 3, lane_y - 3, entry + 3, lane_y + 3,
                                       fill=beam_color, outline="#fff", tags=("plan_beam",))
                    if len(ray) == 4:
                        canvas.create_line(next_x, lane_y, x(ray[3][0]), lane_y,
                                           arrow="last", dash=(5, 3), fill=beam_color, width=2, tags=("plan_beam",))
                        canvas.create_polygon(next_x - 4, lane_y, next_x, lane_y - 4,
                                              next_x + 4, lane_y, next_x, lane_y + 4,
                                              fill="#fff", outline=beam_color, tags=("plan_beam",))
        canvas.create_line(left - 12, top, left - 12, bottom, arrow="both", fill="#27704b")
        canvas.create_text(left - 19, (top + bottom) / 2, text=f"{span:.2f} mm", angle=90, fill="#27704b")
        if canvas.find_withtag("plan_beam"):
            canvas.create_text(44, height - 12, anchor="sw", fill="#334155",
                               text="대표 빔 투영   ● 입사점   ◇ 반사점   점선 → 반사 이후   (좌우 표시 간격은 실제 Z와 무관)")
        self.render_annotations(canvas)
        self.draw_rulers(canvas)
        canvas.create_text(width - 12, height - 12, text="X →   Z ↑", anchor="se", fill="#334155")

    @staticmethod
    def draw_slope_angle(canvas, vertex, end, tags=("face_angle",), *, show_axes=False):
        x, y = vertex
        end_x, end_y = end
        dx, dy = end_x - x, end_y - y
        if hypot(dx, dy) < 1e-8:
            return
        color = "#27704b"
        if abs(dx) < 1e-8 or abs(dy) < 1e-8:
            if show_axes:
                if abs(dx) < 1e-8:
                    canvas.create_text(x + 5, (y + end_y) / 2, text="0.0°",
                                       anchor="w", fill=color, tags=tags)
                else:
                    canvas.create_text((x + end_x) / 2, y - 5, text="90.0°",
                                       anchor="s", fill=color, tags=tags)
            return
        angle = degrees(atan2(abs(dx), abs(dy)))
        start = 270 if dy > 0 else 90
        extent = angle if dx * dy > 0 else -angle
        radius = min(26, hypot(dx, dy) * 0.65)
        reference_y = y + (radius + 5) * (1 if dy > 0 else -1)
        canvas.create_line(x, y, x, reference_y, fill=color,
                           dash=(3, 2), tags=tags)
        canvas.create_arc(x - radius, y - radius, x + radius, y + radius,
                          start=start, extent=extent, style="arc", outline=color, tags=tags)
        label_direction = radians(start + extent / 2)
        label_distance = radius + 8
        canvas.create_text(x + label_distance * cos(label_direction),
                           y - label_distance * sin(label_direction),
                           text=f"{angle:.1f}°", anchor="w" if dx > 0 else "e",
                           fill=color, tags=tags)

    def visible_probes(self):
        return self.probes if self.show_probes.get() else ()

    def weld_index_dimensions(self):
        outline = self.piece_outline
        if not self.show_probe_index.get() or (outline is not None and outline.butt_gap is None):
            return []
        return [
            (offset.get() + direction * WEDGE_FRONT, color, label)
            for offset, _, color, direction, _, label, _, hardware, _ in self.visible_probes()
            if not hardware.get("side_mount")
        ]

    def draw(self, _event=None, *, report=False):
        if not report:
            if self.piece_outline:
                self.thickness_slider.grid_remove()
                self.outline_thickness_label.configure(
                    text=f"모재 최대 두께 (외곽선): {self.piece_outline.maximum_thickness:.2f} mm")
                editable = (self.piece_outline.butt_gap is not None and self.outline_draft is None
                            and not (self.piece_outline.manual_outer or self.piece_outline.manual_root))
                self.outline_thickness_button.state(["!disabled" if editable else "disabled"])
                self.outline_thickness_panel.grid()
            else:
                self.outline_thickness_panel.grid_remove()
                self.thickness_slider.grid()
        if not report and self.tabs.select() == str(self.plan):
            self.draw_plan()
        elif not report and self.tabs.select() == str(self.scene):
            self.draw_scene()
        canvas = self.canvas
        canvas.delete("all")
        width, height = (1200, 660) if report else (canvas.winfo_width(), canvas.winfo_height())
        edge = self.piece_length.get() / 2
        outline = self.piece_outline
        filled_butt = self.filled_butt_outline()
        left_x, right_x = self.part_x_limits()
        thickness = self.thickness.get()
        incline = self.piece_incline()
        tallest = max((probe[-2]["wedge_height"] for probe in self.probes), default=32)
        top = -max(tallest + 10 + max(0, incline) * 85, incline * edge)
        bottom_depth = thickness + max(0, -incline * edge)
        if outline:
            envelope = filled_butt or outline
            top = min(y for _, y in envelope.top) - tallest - 10
            bottom_depth = max(y for _, y in envelope.bottom)
        index_dimensions = self.weld_index_dimensions()
        row_spacing = 24
        reserve = 22 + len(index_dimensions) * row_spacing if index_dimensions else 0
        scale = min(max(1, width - 32) / max(250, 2 * abs(left_x), 2 * abs(right_x)),
                    max(1, height - 64 - reserve) / (bottom_depth - top)) * (1 if report else self.view_zoom[canvas])
        center_y = (top + bottom_depth) / 2
        pan_x, pan_y = (0, 0) if report else self.view_pan[canvas]
        origin_x = width / 2 + pan_x
        origin_y = (height - reserve) / 2 - center_y * scale + pan_y
        self.annotation_views[canvas] = (origin_x, origin_y, scale, 1)

        def surface(x):
            return PlateOutline.height(outline.member_at(x).top, x) if outline else -incline * max(x, 0)

        def points(*coordinates):
            return [pixel for x, y in coordinates for pixel in (origin_x + x * scale, origin_y + y * scale)]

        if self.outline_draft is not None:
            canvas.create_line(origin_x, 27, origin_x, height, fill="#91a6bb", dash=(3, 4))
            canvas.create_line(36, origin_y, width, origin_y, fill="#91a6bb", dash=(3, 4))
            help_text = "새 시험체 외곽선 · 좌클릭으로 연결 · 우클릭으로 현재 선 마감 · Esc 취소"
            canvas.create_text(46, 35, anchor="nw", text=help_text, fill="#334155")
            self.render_annotations(canvas)
            self.draw_rulers(canvas)
            self.preview_piece_outline()
            return

        if not report:
            canvas.create_text(46, 35, anchor="nw", text="단면 스케치 · 예시 빔 경로 (mm)", fill="#334155")
        if outline:
            if filled_butt:
                canvas.create_polygon(*points(*filled_butt.top, *reversed(filled_butt.bottom)),
                                      fill="#f6d6a8", outline="#9a6327", tags=("butt_weld_fill",))
            members = outline.members()
            for member in members:
                canvas.create_polygon(*points(*member.top, *reversed(member.bottom)), fill="#fff",
                                      outline="#475569", tags=("joint_member",))
            for member, index, outward in ((members[0], 0, -1), (members[-1], -1, 1)):
                top, bottom = member.top[index], member.bottom[index]
                vertex, end = sorted((top, bottom), key=lambda point: outward * point[0], reverse=True)
                x, y, end_x, end_y = points(vertex, end)
                self.draw_slope_angle(canvas, (x, y), (end_x, end_y))
        else:
            canvas.create_polygon(*points((-edge, 0), (0, 0), (edge, surface(edge)),
                                         (edge, surface(edge) + thickness), (0, thickness), (-edge, thickness)),
                                  fill="#fff", outline="#475569")
            self.draw_weld(canvas, points, surface, thickness, self.weld, self.cap_overlaps)
            dimension = "#27704b"
            canvas.create_line(*points((-edge + 6, 0), (-edge + 6, thickness)), fill=dimension, arrow="both")
            canvas.create_text(*points((-edge + 10, thickness / 2)), text=f"{thickness:.2f} mm", anchor="w", fill=dimension)
        for offset, enabled, color, direction, kind, label, _scan_z, hardware, beamsets in self.visible_probes():
            if hardware.get("side_mount"):
                continue
            x = offset.get()
            def local(u, depth):
                world_x = x + direction * u
                return world_x, surface(world_x) + depth

            wedge = wedge_profile(hardware)
            if hardware["show_wedge"]:
                canvas.create_polygon(*points(*(local(*point) for point in wedge.outline())),
                                      fill="#a9a5de", outline="#343454", tags=("wedge_body",))
                self.draw_probe_mount(canvas, points, local, wedge, hardware, label)
            if hardware["show_wedge"] and self.editing_beamset and self.editing_beamset[0] is beamsets:
                index = self.editing_beamset[1]
                selected_order = element_order(beamsets[index], hardware["reverse_elements"]) if index < len(beamsets) else hardware["reverse_elements"]
                low, high = (hardware["elements"], 1) if selected_order else (1, hardware["elements"])
                for fraction, number in ((0, low), (1, high)):
                    u, depth = wedge.transducer_point(fraction, hardware["pitch"], hardware["elements"])
                    canvas.create_text(*points(local(u, depth - 7)), text=str(number), fill="#18283c")
            if enabled.get() and hardware["show_wedge"]:
                for beam_color, path in probe_rays(x, direction, kind, color, thickness, incline, edge,
                                                   beamsets=beamsets, pitch=hardware["pitch"],
                                                   element_count=hardware["elements"], wedge_speed=hardware["velocity"],
                                                   part_speed=self.shear.get(), reverse_elements=hardware["reverse_elements"],
                                                   wedge=wedge, caps=self.ray_caps(), outline=filled_butt or outline):
                    active = self.editing_beamset
                    tags = ()
                    if active:
                        selected = active[0] is beamsets and beam_color == beamset_color(active[1], color)
                        if selected:
                            tags = ("active_beam",)
                        else:
                            beam_color = "#aebaca"
                    canvas.create_line(*points(*path), fill=beam_color, tags=(*tags, "section_beam"))
                    if tags:
                        entry_x, entry_y = points(path[1])
                        canvas.create_oval(entry_x - 2, entry_y - 2, entry_x + 2, entry_y + 2,
                                           fill=beam_color, outline="", tags=("active_entry",))

        canvas.tag_raise("active_beam")
        canvas.tag_raise("active_entry")

        if not report and self.manual_cap_draft is not None:
            _, vertices = self.manual_cap_draft
            if len(vertices) >= 2:
                canvas.create_line(*points(*PlateOutline.smooth_cap(vertices)), fill="#9a3412", width=2, dash=(4, 3))
            for vertex in vertices:
                px, py = points(vertex)
                canvas.create_oval(px - 3, py - 3, px + 3, py + 3, fill="#9a3412", outline="")

        for row, (front, color, label) in enumerate(index_dimensions):
            front_x, front_y = points((front, surface(front)))
            center_x, plate_y = points((0, bottom_depth if outline else thickness))
            y = plate_y + 24 + row * row_spacing
            canvas.create_line(front_x, front_y, front_x, y + 2, fill=color, dash=(2, 3), tags=("probe_index",))
            canvas.create_line(center_x, plate_y, center_x, y + 2, fill="#64748b", dash=(2, 3), tags=("probe_index",))
            canvas.create_line(center_x, y, front_x, y, fill=color, arrow="both", tags=("probe_index",))
            canvas.create_text((center_x + front_x) / 2, y - 2, anchor="s", fill=color,
                               text=f"{label} 인덱스 {abs(front):.2f} mm", tags=("probe_index",))

        offset = self.index_offset.get()
        if offset:
            bottom = surface(offset) + thickness
            canvas.create_line(*points((offset, bottom - 7), (offset, bottom + 5)), fill="#475569", dash=(3, 2))
            canvas.create_text(*points((offset, bottom + 7)), text=f"인덱스 {offset:+.2f} mm", anchor="n", fill="#334155",
                               tags=("piece_index",))
        self.render_annotations(canvas)
        if not report:
            self.draw_rulers(canvas)


if __name__ == "__main__":
    window = tk.Tk()
    Viewer(window)
    try:
        window.mainloop()
    except KeyboardInterrupt:
        window.destroy()
