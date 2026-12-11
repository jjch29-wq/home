"""Interactive cross-section sketch and BeamTool 8 settings viewer."""

import csv
from dataclasses import asdict, dataclass, replace
from functools import cache, cached_property
import json
import re
from math import asin, atan2, ceil, cos, degrees, floor, hypot, isclose, isfinite, log10, pi, radians, sin, sqrt, tan
from pathlib import Path
from tempfile import NamedTemporaryFile
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
import webbrowser
from xml.etree import ElementTree
from uuid import uuid4

from inspect_project import read_workspace
from review_report import INSTRUMENT_FIELDS, REPORT_FIELDS, REPORT_LANGUAGES, render_review_sheet, review_kind, section_svg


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
    "5L32-A31": (5.0, 32, .60, 10.0),
}
# Element width used by the BeamTool 8 probe configuration.
BEAMTOOL_ELEMENT_WIDTHS = {"5L32-A31": 0.60}
WEDGE_DIMENSIONS = {
    "SA2-N55S": (69.0, 43.0, 30.0), "SA1-N60S": (30.0, 16.0, 30.0),
    "SA2-N60L": (79.0, 50.0, 30.0),
    "SA3-N45S": (55.0, 30.0, 37.0), "SA3-N60S": (58.0, 32.0, 37.0),
    "SA4-N45S": (90.0, 51.0, 47.0), "SA4-N60S": (86.0, 45.0, 47.0),
    "SA5-N45S": (57.0, 37.0, 47.0), "SA5-N60S": (46.0, 25.0, 43.0),
    "SA11-N55S": (41.0, 29.0, 23.0), "SA12-N55S": (73.0, 45.0, 23.0),
    "SA10-N55S": (23.0, 14.0, 23.0), "SA15-N60S": (18.0, 12.0, 22.0),
    "SA31-N55S": (49.0, 32.0, 30.0), "SA31-N60L": (39.0, 31.0, 30.0),
    "SA31-0L": (40.0, 20.0, 30.0), "SA31-N55S-IHC": (48.58, 32.26, 40.0),
}
WEDGE_SPEC_URLS = {
    "SA2-N55S": "https://ims.evidentscientific.com/en/products/u8720096/u8720096",
    "SA2-N60L": "https://ims.evidentscientific.com/en/products/phased-array-wedges/u8720135",
}
WEDGE_CATALOG_URL = "https://ims.evidentscientific.com/en/probes/wedges"
A27_DMA_PROBE = "4DM16X2SM-16X6-A27"
A27_DNCR_WEDGE = "SA27-DNCR-IHC DMA"
A27_FD15_WEDGE = "SA27-DN55L-FD15-IHC DMA"
A27_TRANSVERSE_GEOMETRY = {A27_DNCR_WEDGE: (4.0, 17.99), A27_FD15_WEDGE: (3.74, 13.10)}
# Eclipse Dual PA catalog for the flat DNCR wedge. Transverse values are
# reference metadata until the section model traces separate Tx/Rx arrays.
A27_DNCR_SETUP = {
    "manufacturer": "Olympus", "transducer_part": A27_DMA_PROBE,
    "frequency": 4.0, "elements": 16, "pitch": 1.0, "element_width": 1.0,
    "passive_width": 6.0,
    "wedge_part": A27_DNCR_WEDGE, "wedge_wave": "longitudinal",
    "velocity": 2.330, "angle": 23.0, "wedge_length": 26.75, "wedge_height": 15.11694,
    "wedge_width": 40.0, "use_element_origin": True, "wedge_x": 19.75, "wedge_xt": 7.0, "wedge_z": 7.4,
}
A27_FLAT_PRESETS = {
    A27_DNCR_WEDGE: A27_DNCR_SETUP,
    A27_FD15_WEDGE: {
        **A27_DNCR_SETUP, "wedge_part": A27_FD15_WEDGE, "angle": 18.68,
        "wedge_length": 28.0, "wedge_height": 14.18038, "wedge_x": 21.17, "wedge_xt": 6.83,
    },
}
# Installed BeamTool 8 PAWedges catalog, "SA2-N60L 5L64" (standard mounting).
SA2_N60L_5L64 = {
    "velocity": 2.33, "angle": 20.0, "wedge_length": 78.14, "wedge_height": 50.0,
    "wedge_width": 35.0, "wedge_x": 64.49, "wedge_xt": 13.65, "wedge_z": 31.4,
}
# BeamTool 8 wedge export, SA31-N55S-IHC.
SA31_N55S_IHC = {
    "velocity": 2.33, "angle": 36.1,
    "wedge_x": 42.6, "wedge_xt": 5.98, "wedge_z": 16.0,
}
PROBE_WEDGE_PRESETS = {
    f"Olympus {probe} + {wedge}": (probe, wedge)
    for probe in OLYMPUS_PROBES for wedge in WEDGE_DIMENSIONS
    if probe.rsplit("-", 1)[-1] == wedge.split("-", 1)[0][1:]
}
WEDGE_FRONT = 9.0
PIPE_SHAPE = "파이프"
MAX_PIECE_THICKNESS = 1000
T_SHAPE = "T형"
DEFAULT_PA_WEDGE_LENGTH = 68.6
T_DIMENSIONS = (
    ("수직판 두께", 20), ("수직판 높이", 50), ("수직판 중심 X", 0), ("루트 간격", 0),
    ("왼쪽 개선 높이", 10), ("왼쪽 개선각 (°)", 35), ("왼쪽 덧살", 2),
    ("오른쪽 개선 높이", 10), ("오른쪽 개선각 (°)", 35), ("오른쪽 덧살", 2),
)
DEFAULT_PIPE_OD = 323.9
# Longitudinal and shear reference velocities in mm/µs.
# Evident Ultrasonic Transducers Technical Notes, table 2 (Steel 1020 and aluminum).
# Tek-Trol 1200A instruction manual, sound speed table (304 and 316).
MATERIAL_VELOCITIES = {
    # Nominal L/S values in mm/µs from Evident's Harisonic and Boston Piezo-Optics tables.
    # None requires both velocities to be supplied for the selected material.
    "Aluminum": (6.32, 3.13),
    "AL 1100-0": (6.35, 3.10),
    "AL 2014": None,
    "AL 2024": None,
    "AL 2117": None,
    "Brass": (4.43, 2.12),
    "Copper": (4.66, 2.26),
    "Gold": (3.24, 1.20),
    "Inconel": (5.82, 3.02),
    "Iron": None,
    "Iron Cast": (4.80, 2.40),
    "Iron Cast - Slow": None,
    "Iron Cast - Fast": None,
    "Lead": (2.16, 0.70),
    "Monel": (6.02, 2.72),
    "Nickel": (5.63, 2.96),
    "Silver": (3.60, 1.59),
    "Silver Nickel": None,
    "Steel 410": None,
    "Steel 1020": (5.89, 3.24),
    "Steel 1095": (5.90, 3.19),
    "Steel - Austenitic": None,
    "Titanium": (6.10, 3.12),
    "Tungsten": (5.18, 2.87),
    "Zircaloy": None,
    "Zirconium": (4.65, 2.25),
    "Ref Steel": None,
    "Stainless Steel 304": (5.92, 3.141),
    "Stainless Steel 316": (5.72, 3.272),
}


def austenitic_longitudinal_material(material):
    grade = r"(?:304|316)L?"
    name = r"(?:stainless(?:\s+steel)?|SUS|STS|SS)"
    return bool(re.search(rf"\b(?:{name}[\s-]*{grade}|{grade}[\s-]+{name})\b", material, re.IGNORECASE))
PROJECT_FILE_TYPES = (("초음파 작업대 프로젝트", "*.utwork.json"), ("JSON", "*.json"))
PROJECT_VERSION = 2
ECHO_VERIFICATION_FIELDS = (("rescan", "재주사 결과"), ("related", "비교 지시 번호"),
                            ("reference", "시험편 비교 결과"), ("opinion", "검사자 의견"))
PAUT_INSTRUMENT_PRESETS = (
    "OMNISCAN_X3(64:128PR) PAUT (QC-0093084)",
    "PAUT MX2 (OMNI2-103085)",
    "OmniScan-MX2 PAUT (OMNI2-100055)",
)
UT_INSTRUMENT_PRESETS = (
    "EPOCH 650 (150128312)",
    "MASTERSCAN 380 (I002561)",
    "MASTERSCAN 380 (I003201)",
    "MASTERSCAN 380 (I005593)",
    "SITESCAN 140 (1403264TC)",
    "SITESCAN 150 (I000760)",
    "SITESCAN 150 (I000950)",
    "USM-35 (8814A)",
)
MASTERSCAN_380_SPECS = (
    "380M 사양표: 펄서 최대 450 V · 펄스 폭 스파이크~2,000 ns · 수신 게인 0~110 dB",
    "PRF: 380M 사양표 35~5,000 Hz · 380 사용자 가이드의 PRF MAX 메뉴 35~1,000 Hz 프리셋",
    "장비 버전과 실제 검사값은 장비 화면에서 확인하세요.",
)
MASTERSCAN_380_SOURCES = (
    ("Sonatest 380M 사양표", "https://www.ndtmart.com/info/Masterscan%20Series%20350M%20380M.pdf#page=4"),
    ("Masterscan 380 사용자 가이드", "https://shearwave.ru/wp-content/uploads/2014/09/380-Users-Guide-ru.pdf#page=26"),
)
OMNISCAN_X3_64_SPECS = (
    "64:128PR · 유효 디지털화 최대 100 MHz (16비트) · A스캔 최대 16,384점 · 최대 PRF 20 kHz",
    "PA 펄서: 10 / 20 / 40 / 80 / 120 / 160 Vpp · 펄스 폭 30~1,000 ns",
)
OMNISCAN_X3_64_SOURCES = (
    ("Evident X3 시리즈 사양", "https://ims.evidentscientific.com/en/products/flaw-detectors/omniscan-x3"),
    ("X3 64 사용자 설명서", "https://adobeassets.evidentscientific.com/content/dam/downloads/276829658/OmniScan_X3_UserManual_Instructions_JA_202210.pdf#page=65"),
)
OMNISCAN_MX2_SPECS = (
    "OMNI-M2-PA1664 / PA16128 / PA32128 / PA32128PR 모듈 기준. 실기기의 장착 모듈을 확인하세요.",
    "유효 디지털화 최대 100 MHz · A스캔 최대 8,192점 · C스캔 최대 펄스 반복률 10 kHz",
    "PA 펄서: 40 / 80 / 115 V · 펄스 폭 30~500 ns · 수신 게인 0~80 dB",
)
OMNISCAN_MX2_SOURCES = (
    ("Evident MX2 모듈 설명서 부록 M", "https://adobeassets.evidentscientific.com/content/dam/downloads/276829662/OmniScan_MX_and_MX2_User_Instructions_EN_202209.pdf#page=192"),
)
INSTRUMENT_REFERENCE_FIELDS = {
    "MASTERSCAN 380 / 380M": {
        "pulser": "380M: 최대 450 V / 스파이크~2,000 ns",
        "gain": "게인 설정 범위 0~110 dB",
        "acquisition": "380M: PRF 35~5,000 Hz / 380: PRF MAX 메뉴 35~1,000 Hz 프리셋",
    },
    "OmniScan X3 64": {
        "sampling": "유효 디지털화 최대 100 MHz (16비트) / A스캔 최대 16,384점",
        "pulser": "PA: 10 / 20 / 40 / 80 / 120 / 160 Vpp / 펄스 폭 30~1,000 ns",
        "acquisition": "최대 PRF 20 kHz",
    },
    "OmniScan MX2": {
        "sampling": "OMNI-M2 PA 모듈: 유효 디지털화 최대 100 MHz / A스캔 최대 8,192점",
        "pulser": "OMNI-M2 PA 모듈: 40 / 80 / 115 V / 펄스 폭 30~500 ns",
        "gain": "OMNI-M2 PA 모듈: 게인 설정 범위 0~80 dB",
        "acquisition": "OMNI-M2 PA 모듈: C스캔 최대 펄스 반복률 10 kHz",
    },
}
INSTRUMENT_REFERENCE_VALUES = {
    "MASTERSCAN 380 / 380M": {
        "pulser": "최대 450 V / 스파이크~2,000 ns (380M)",
        "gain": "0~110 dB",
        "acquisition": "35~5,000 Hz (380M) / 35~1,000 Hz (380 메뉴)",
    },
    "OmniScan X3 64": {
        "sampling": "최대 100 MHz (16비트) / 최대 16,384점",
        "pulser": "10 / 20 / 40 / 80 / 120 / 160 Vpp / 30~1,000 ns",
        "acquisition": "최대 20 kHz",
    },
    "OmniScan MX2": {
        "sampling": "최대 100 MHz / 최대 8,192점",
        "pulser": "40 / 80 / 115 V / 30~500 ns",
        "gain": "0~80 dB",
        "acquisition": "최대 10 kHz (C스캔)",
    },
}
PROBE_KINDS = ("PA", "듀얼 PA", "TOFD", "일반 UT")
MWB_PRESETS = {45: "MWB 45-4", 60: "MWB 60-4", 70: "MWB 70-4"}
# Model/angle/location snapshot from the Central equipment reference, 2026-11-27.
# Keep the default list usable without access to the Central app or its data files.
DEFAULT_UT_CATALOG = (
    ("2C10X10A45", 45, "경인사무소-본점"),
    ("2C14X14A45", 45, "경인사무소-본점"),
    ("2C14X14A70", 70, "경인사무소-본점"),
    ("2C16X16 A70", 70, "경인사무소-본점"),
    ("2C16X16A45", 45, "경인사무소-본점"),
    ("2C8ⅹ14LAD70", 70, "경인사무소-본점"),
    ("2Z10X10R", 45, "경인사무소-본점"),
    ("5C10X10A70", 70, "경인사무소-본점"),
    ("5C10×10A70", 70, "경인사무소-본점"),
    ("A5013", 70, "경인사무소-본점"),
    ("A609-S", 70, "경인사무소-본점"),
    ("D7908", 70, "경인사무소-본점"),
    ("D791-RM", 70, "경인사무소-본점"),
    ("HS-7427-2/45", 45, "경인사무소-본점"),
    ("KA4-70 (8×9)", 70, "경인사무소-본점"),
    ("KL5-45", 45, "경인사무소-본점"),
    ("KL5-60", 60, "경인사무소-본점"),
    ("MWB 45-4", 45, "경인사무소-본점"),
    ("MWB 60-4", 60, "경인사무소-본점"),
    ("MWB 70-4", 70, "경인사무소-본점"),
    ("MWB45", 45, "경인사무소-본점"),
    ("MWB45-2", 45, "경인사무소-본점"),
    ("MWB60-2", 60, "경인사무소-본점"),
    ("MWB70-2", 70, "경인사무소-본점"),
    ("MWB70-4 (8×9)", 70, "경인사무소-본점"),
    ("SWB70-2", 70, "경인사무소-본점"),
    ("TKS45", 45, "경인사무소-본점"),
    ("TKS5C5×5A30", 30, "경인사무소-본점"),
    ("TKS5C5×5A35", 35, "경인사무소-본점"),
    ("TKS5C5×5A40", 40, "경인사무소-본점"),
    ("TKS5C5×5A45", 45, "경인사무소-본점"),
    ("TKS5C5×5A50", 50, "경인사무소-본점"),
    ("TKS5C5×5A55", 55, "경인사무소-본점"),
    ("TKS5C5×5A60", 60, "경인사무소-본점"),
    ("TKS60", 60, "경인사무소-본점"),
    ("TKS60-2 (16×16)", 60, "경인사무소-본점"),
    ("TKS70-2", 70, "경인사무소-본점"),
    ("TKS70-4", 70, "경인사무소-본점"),
    ("U-PRO45", 45, "경인사무소-본점"),
    ("U-PRO70-4", 70, "경인사무소-본점"),
    ("WB70-2 (20×22)", 70, "경인사무소-본점"),
)


# Serial numbers matched to the default equipment snapshot by MaterialID.
DEFAULT_UT_SERIALS = {
    ("2Z10X10R", 45): ("JR1399",),
    ("KL5-45", 45): ("H6005", "H6006",),
    ("HS-7427-2/45", 45): ("H9163",),
    ("MWB45-2", 45): ("56921-6976",),
    ("MWB 45-4", 45): ("56927-26651", "56927-56190", "56927-58799",),
    ("2C16X16A45", 45): ("ACUA017",),
    ("2C14X14A45", 45): ("ACUA001",),
    ("2C10X10A45", 45): ("ACPA32", "ACPA33",),
    ("MWB45", 45): ("56927-35905", "56927-52290", "56927-58233",),
    ("U-PRO45", 45): ("D4065",),
    ("TKS45", 45): ("ACUA009", "ACUC31",),
    ("KL5-60", 60): ("H7793", "H7794", "H7798",),
    ("MWB60-2", 60): ("56922-05004", "57000-51382",),
    ("MWB 60-4", 60): ("56928-17156", "56928-17283", "56928-17312", "56928-35552", "56928-52153", "56928-57116", "56929-52302",),
    ("TKS60", 60): ("ACUB001", "ACUB17", "AFPB54",),
    ("MWB70-2", 70): ("56923-5617",),
    ("A5013", 70): ("572702",),
    ("5C10X10A70", 70): ("AFPB11", "AFPC017", "AFPC018",),
    ("2C14X14A70", 70): ("ACUC002",),
    ("2C16X16 A70", 70): ("ACUC020",),
    ("D791-RM", 70): ("556223",),
    ("A609-S", 70): ("16306", "514619",),
    ("D7908", 70): ("1271887",),
    ("MWB 70-4", 70): ("56929-40641", "56929-71089", "56929-84005", "56929-92222", "56929-92244", "56929-92258",),
    ("SWB70-2", 70): ("58416-01771",),
    ("U-PRO70-4", 70): ("H5817",),
    ("TKS70-2", 70): ("ACUC19",),
    ("TKS70-4", 70): ("H0006",),
    ("2C8ⅹ14LAD70", 70): ("DLANC006",),
    ("KA4-70 (8×9)", 70): ("H6323",),
    ("5C10×10A70", 70): ("AFPC023",),
    ("MWB70-4 (8×9)", 70): ("56929-59715",),
    ("WB70-2 (20×22)", 70): ("57001-51556",),
    ("TKS60-2 (16×16)", 60): ("ACUB016",),
    ("TKS5C5×5A30", 30): ("AFKA79",),
    ("TKS5C5×5A35", 35): ("AFKA81",),
    ("TKS5C5×5A40", 40): ("AFKA84",),
    ("TKS5C5×5A45", 45): ("AFKA87",),
    ("TKS5C5×5A50", 50): ("AFKA92",),
    ("TKS5C5×5A55", 55): ("AFKA93",),
    ("TKS5C5×5A60", 60): ("AFKA98",),
}


def read_ut_catalog(path):
    content = path.read_text(encoding="utf-8-sig").strip()
    if path.suffix.casefold() == ".gs":
        declaration = re.search(r"(?m)^\s*var\s+CENTRAL_REFERENCE\s*=\s*", content)
        if declaration is None:
            raise ValueError("중앙지사 장비 참조 목록(Reference.gs)을 선택하세요.")
        content = content[declaration.end():].removesuffix(";")
    data = json.loads(content)
    config = data.get("config", data) if isinstance(data, dict) else None
    rows = config.get("material_catalog") if isinstance(config, dict) else None
    if not isinstance(rows, list):
        raise ValueError("장비 목록에 material_catalog 항목이 없습니다.")
    probes = {}
    for row in rows:
        if not isinstance(row, dict) or row.get("active") is not True or row.get("role") != "aux":
            continue
        methods = row.get("methods")
        if not isinstance(methods, list) or "UT" not in methods:
            continue
        name, model = row.get("name"), row.get("model")
        if not isinstance(name, str) or not isinstance(model, str) or "사각" not in name:
            continue
        match = re.search(r"(\d+(?:\.\d+)?)\s*[°˚도]", name)
        if not model.strip() or match is None or not 0 < float(match[1]) <= 80:
            continue
        model = " ".join(model.split())
        angle = float(match[1])
        known = MWB_PRESETS.get(angle)
        if known and model.replace(" ", "").upper() == known.replace(" ", "").upper():
            model = known
        warehouse = row.get("warehouse")
        sites = probes.setdefault((model, angle), set())
        if isinstance(warehouse, str) and warehouse.strip():
            sites.add(warehouse.strip())
    if not probes:
        raise ValueError("사용 중인 UT 사각탐촉자 모델과 굴절각을 찾을 수 없습니다.")
    return [(model, angle, ", ".join(sorted(sites))) for (model, angle), sites in sorted(probes.items())]
DRAW_TOOLS = ("선택", "화면 이동", "선", "사각형", "원", "문자", "거리 치수", "결함선", "시험체 외곽선")
HARDWARE_DEFAULTS = {"transducer_part": "", "manufacturer": "", "serial_number": "",
                     "frequency": 5.0, "elements": 64, "pitch": 0.6,
                     "element_width": 0.5, "passive_width": 10.0, "instrument": 1, "channel": 1,
                     "wedge_part": "", "velocity": 2.4, "wedge_width": 20.0, "angle": 36.0,
                     "wedge_length": 54.0, "wedge_height": 32.0, "reverse_elements": False,
                     "show_wedge": True, "use_element_origin": False, "wedge_wave": "",
                     "wedge_x": 58.6, "wedge_xt": 10.0, "wedge_z": 11.0}


def known_wedge_wave(wedge, transducer):
    if transducer == A27_DMA_PROBE and wedge in A27_FLAT_PRESETS:
        return "longitudinal"
    if transducer.strip().upper() in MWB_PRESETS.values():
        return "shear"
    match = re.fullmatch(r"SA\d+-(?:N\d+|0)(S|L)(?:-.*)?", wedge.strip().upper())
    if match:
        return "shear" if match[1] == "S" else "longitudinal"
    return ""


def matches_probe_wave(hardware, longitudinal):
    wave = known_wedge_wave(hardware["wedge_part"], hardware["transducer_part"]) or hardware.get("wedge_wave", "")
    return wave == "longitudinal" if longitudinal else wave != "longitudinal"


def probe_family(part):
    return part.rsplit("-", 1)[-1] if part in OLYMPUS_PROBES else ""


@dataclass(frozen=True)
class WedgeProfile:
    length: float = 54.0
    height: float = 32.0
    angle: float = 36.0
    first_element_x: float | None = None
    first_element_z: float | None = None
    centered_entry: bool = False
    direct_preview: bool = False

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

    def compact_housing(self, entry_u=None):
        # Shrink the symbol around the contact center, without moving the beam or wedge front.
        center = (self.rear + WEDGE_FRONT) / 2 if entry_u is None else entry_u
        half = 8.5
        height = 11.0
        return ((center - half, 0), (center + half, 0), (center + half, -height),
                (center - half, -height))

    def housing_sole_line(self, entry_u=None):
        # Type 23 specifies the lower step height, without a lateral inset dimension.
        left, right, *_ = self.compact_housing(entry_u)
        y = -2.0
        return ((left[0], y), (right[0], y))

    def element_point(self, index, pitch):
        angle = radians(self.angle)
        distance = index * pitch
        return WEDGE_FRONT - self.first_element_x + distance * cos(angle), -self.first_element_z - distance * sin(angle)

    def transducer_point(self, fraction, pitch=0.6, count=64):
        if self.first_element_x is not None:
            return self.element_point(fraction * (count - 1), pitch)
        (u0, y0), (u1, y1) = self.ramp()
        t = .5 if count == 1 else .12 + .76 * fraction
        return u0 + (u1 - u0) * t, y0 + (y1 - y0) * t

    def transducer_outline(self, pitch=0.6, count=64):
        (u0, y0), (u1, y1) = self.transducer_point(0, pitch, count), self.transducer_point(1, pitch, count)
        if count == 1:
            angle = radians(self.angle)
            u0, y0 = u0 - pitch * cos(angle) / 2, y0 + pitch * sin(angle) / 2
            u1, y1 = u1 + pitch * cos(angle) / 2, y1 - pitch * sin(angle) / 2
        length = hypot(u1 - u0, y1 - y0)
        body_height = 8 if count == 1 else 3
        dx, dy = body_height * (y1 - y0) / length, -body_height * (u1 - u0) / length
        return ((u0, y0), (u0 + dx, y0 + dy), (u1 + dx, y1 + dy), (u1, y1))


def wedge_profile(hardware):
    if hardware["transducer_part"] in MWB_PRESETS.values() and hardware["elements"] == 1:
        return WedgeProfile(hardware["wedge_length"], hardware["wedge_height"], hardware["angle"],
                            centered_entry=True)
    if hardware["use_element_origin"]:
        return WedgeProfile(hardware["wedge_x"] + hardware["wedge_xt"], hardware["wedge_height"],
                            hardware["angle"], hardware["wedge_x"], hardware["wedge_z"],
                            direct_preview=hardware["transducer_part"] == A27_DMA_PROBE)
    return WedgeProfile(hardware["wedge_length"], hardware["wedge_height"], hardware["angle"])


def a27_transverse_axes(angle, source_height, thickness, wedge_speed, part_speed, wedge_part):
    """Projected central axes on a flat interface under symmetric roof steering."""
    if not (0 <= angle < 90 and source_height > 0 and thickness > 0 and wedge_speed > 0 and part_speed > 0):
        return None
    roof, separation = A27_TRANSVERSE_GEOMETRY[wedge_part]
    roof_component = sin(radians(roof))
    polar_component = sin(radians(angle))
    wedge_tangent = polar_component * wedge_speed / part_speed
    refracted_component = roof_component * part_speed / wedge_speed
    if refracted_component > polar_component or wedge_tangent >= 1:
        return None
    wedge_normal = sqrt(1 - wedge_tangent ** 2)
    part_normal = cos(radians(angle))
    half_separation = separation / 2
    entry = half_separation - source_height * roof_component / wedge_normal
    slope = refracted_component / part_normal
    crossing = entry / slope
    left = ((-half_separation, -source_height), (-entry, 0), (-entry + thickness * slope, thickness))
    right = tuple((-x, depth) for x, depth in left)
    return left, right, crossing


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
    ut_skip: float = 1.0
    beam_count: int | None = None
    zone_name: str = ""
    focus_length: float = 0.0
    gate_start: float = 0.0
    gate_length: float = 0.0
    gate2_length: float = 0.0
    pa_display_skip: float = 1.0
    pa_crop_mode: str = "skip"
    pa_crop_limit: float = 50.0
    spread_drop_db: float = -6.0
    focus_mode: str = "half_path"

    def angle_interval(self):
        if self.beam_count is not None and self.beam_count > 1:
            return (self.stop - self.start) / (self.beam_count - 1)
        return self.step

    def angles(self):
        if self.beam_count is not None:
            if self.beam_count == 1:
                return [self.start]
            interval = self.angle_interval()
            return [self.start + index * interval for index in range(self.beam_count - 1)] + [self.stop]
        count = floor((self.stop - self.start) / self.step + 1e-9) + 1
        return [self.start + index * self.step for index in range(count)]


class PaRayPath(list):
    def __init__(self, points, beamset_index, angle, first_face):
        super().__init__(points)
        self.beamset_index = beamset_index
        self.angle = angle
        self.first_face = first_face


def pa_unfocused_estimate(active, passive, frequency, velocity, drop_db):
    """Homogeneous-medium rectangular aperture estimate, without wedge or steering."""
    wavelength = velocity / frequency
    short, long = sorted((active, passive))
    factors = (0.99, 0.99, 0.99, 0.99, 1.00, 1.01, 1.04, 1.09, 1.15, 1.25, 1.37)
    position = min(10.0, 10 * short / long)
    index = min(9, int(position))
    factor = factors[index] + (position - index) * (factors[index + 1] - factors[index])
    near_field = factor * long ** 2 / (4 * wavelength)
    target = 10 ** (drop_db / 20)
    lo, hi = 0.0, pi
    for _ in range(32):
        middle = (lo + hi) / 2
        if sin(middle) / middle > target:
            lo = middle
        else:
            hi = middle
    ratio = (lo + hi) * wavelength / (2 * pi * active)
    return near_field, degrees(asin(ratio)) if ratio <= 1 else None


def pa_refracted_aperture(active, wedge_angle, refracted_angle, wedge_speed, part_speed):
    """Project a parallel incident bundle across a flat refracting interface."""
    theta = radians(refracted_angle)
    sine = wedge_speed / part_speed * sin(theta)
    if abs(sine) >= 1:
        return None
    alpha = asin(sine)
    projected = active * cos(alpha - radians(wedge_angle)) * cos(theta) / cos(alpha)
    return projected if projected > 0 else None


def pa_display_path(path, beamset, velocity):
    if beamset.pa_crop_mode == "skip":
        return path[:3] if beamset.pa_display_skip == 0.5 else path
    remaining = beamset.pa_crop_limit
    if beamset.pa_crop_mode == "time":
        remaining *= velocity
    points = path[:2]
    for start, end in zip(path[1:], path[2:]):
        length = hypot(end[0] - start[0], end[1] - start[1])
        if length > remaining:
            fraction = remaining / length
            points.append(tuple(a + fraction * (b - a) for a, b in zip(start, end)))
            break
        points.append(end)
        remaining -= length
    return points


def pa_gate_ranges(beamset):
    first_end = beamset.gate_start + beamset.gate_length
    return [(start, end, color) for start, end, color in (
        (beamset.gate_start, first_end, "#00836b"),
        (first_end, first_end + beamset.gate2_length, "#e38a28"),
    ) if end > start]


def pa_flat_focus_law(sources, target, interface_y, contact, wedge_speed, part_speed):
    """Find refracted paths and relative transmit delays for a flat interface."""
    if target[1] <= interface_y or not sources or any(y >= interface_y for _, y in sources):
        return []
    paths = []
    for sx, sy in sources:
        tx, ty = target
        wedge_depth, part_depth = interface_y - sy, ty - interface_y
        lo, hi = sorted((sx, tx))
        for _ in range(40):
            x = (lo + hi) / 2
            derivative = ((x - sx) / (wedge_speed * hypot(x - sx, wedge_depth))
                          + (x - tx) / (part_speed * hypot(x - tx, part_depth)))
            if derivative < 0:
                lo = x
            else:
                hi = x
        x = (lo + hi) / 2
        if not contact[0] <= x <= contact[1]:
            return []
        travel = hypot(x - sx, wedge_depth) / wedge_speed + hypot(x - tx, part_depth) / part_speed
        paths.append(((sx, sy), (x, interface_y), target, travel))
    latest = max(travel for *_, travel in paths)
    return [(source, crossing, target, latest - travel) for source, crossing, target, travel in paths]


def pa_focus_distance(path, beamset, flat_top):
    if beamset.focus_length <= 0:
        return None
    if beamset.focus_mode == "half_path":
        return beamset.focus_length
    if not flat_top or len(path) < 3:
        return None
    entry, end = path[1:3]
    depth = end[1] - entry[1]
    if depth <= 0:
        return None
    first_length = hypot(end[0] - entry[0], depth)
    target = beamset.focus_length
    if beamset.focus_mode == "reflected_depth":
        if not 0 < target < depth:
            return None
        target = 2 * depth - target
    if target < depth:
        return target / depth * first_length
    if (beamset.focus_mode == "true_depth" or len(path) < 4
            or path.first_face != "bottom"):
        return None
    reflected_end = path[3]
    rise = end[1] - reflected_end[1]
    if not 0 <= target - depth <= rise or rise <= 0:
        return None
    return first_length + (target - depth) / rise * hypot(reflected_end[0] - end[0], rise)


def pa_sound_path_interval(path, start_distance, end_distance):
    """Return the portion of the specimen path inside the requested interval."""
    points = []
    distance = 0.0
    for start, end in zip(path[1:], path[2:]):
        length = hypot(end[0] - start[0], end[1] - start[1])
        if not length:
            continue
        low = max(distance, start_distance)
        high = min(distance + length, end_distance)
        if low <= high:
            for position in (low, high):
                fraction = (position - distance) / length
                point = tuple(a + fraction * (b - a) for a, b in zip(start, end))
                if not points or point != points[-1]:
                    points.append(point)
        distance += length
        if distance >= end_distance:
            break
    return points


class UtRayPath(list):
    def __init__(self, source, entry):
        super().__init__((source, entry))
        self.skip_marks = []


def crosses_root_land(start, end, thickness, root_height, root_gap):
    """Check the beam centerline against the nominal root land in an axial section."""
    x1, y1 = start
    x2, y2 = end
    low = max(min(y1, y2), thickness - root_height)
    high = min(max(y1, y2), thickness)
    if low > high:
        return False
    if isclose(y1, y2, abs_tol=1e-9):
        left, right = sorted((x1, x2))
    else:
        left, right = sorted(x1 + (x2 - x1) * (y - y1) / (y2 - y1) for y in (low, high))
    return left <= root_gap / 2 + 1e-9 and right >= -root_gap / 2 - 1e-9


def plate_surface(x, incline, left_incline=0):
    return left_incline * x if x < 0 else -incline * x


def cap_vertices(half_span, depth, height, incline, left_incline=0):
    return [(x, plate_surface(x, incline, left_incline) + depth + height * (1 - (x / half_span) ** 2))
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


def t_section(length, thickness, dimensions, full_penetration=False):
    width, height, center, gap, lh, la, lc, rh, ra, rc = dimensions
    if (not all(isfinite(value) for value in dimensions)
            or not (0 < width <= 1000 and 0 < height <= 1000 and 0 <= gap <= 20)
            or not all(0 <= h < height and 0 <= a <= 80 and 0 <= c <= 30
                       for h, a, c in ((lh, la, lc), (rh, ra, rc)))):
        raise ValueError("수직판 치수, 루트 간격 및 좌우 개선·덧살 범위를 확인하세요.")
    left, right = center - width / 2, center + width / 2
    left_run, right_run = lh * tan(radians(la)), rh * tan(radians(ra))
    if full_penetration:
        total_run = left_run + right_run
        if total_run <= 0:
            raise ValueError("완전용입 개선에는 양수인 개선 높이와 각도가 필요합니다.")
        scale = width / total_run
        lh, rh = lh * scale, rh * scale
        if max(lh, rh) >= height:
            raise ValueError("현재 개선각으로는 두께 끝까지 개선할 수 없습니다. 개선각 또는 수직판 높이를 늘리세요.")
        root_left = root_right = left + width * left_run / total_run
    else:
        root_left, root_right = left + left_run, right - right_run
    left_toe = left if lh else left - lc
    right_toe = right if rh else right + rc
    edge = length / 2
    if not full_penetration and root_left >= root_right:
        raise ValueError("부분용입의 루트 폭은 양수여야 합니다.")
    if (not lh and lc >= height) or (not rh and rc >= height):
        raise ValueError("백 덧살 높이는 수직판 높이보다 작아야 합니다.")
    if not -edge <= left_toe < right_toe <= edge:
        raise ValueError("수직판과 덧살이 수평판 안에 있어야 합니다.")
    top = -gap - height
    member = ((left, top), (right, top), (right, -gap - rh),
              (root_right, -gap), (root_left, -gap), (left, -gap - lh))
    member = tuple(dict.fromkeys(member))
    plate = ((-edge, 0), (edge, 0), (edge, thickness), (-edge, thickness))

    def side_cap(edge, toe, bevel_height, crown):
        shoulder = (edge, -gap - bevel_height)
        run = toe - edge
        if bevel_height:
            outward = -1 if edge == left else 1
            bulge = min(1.0, bevel_height * .1, length / 2 - abs(edge))
            interior = tuple((edge + outward * bulge * sin(pi * t), shoulder[1] * (1 - t))
                             for t in (i / 16 for i in range(1, 16)))
            return (shoulder, *interior, (toe, 0))
        if not crown:
            return (shoulder, (toe, 0))
        return tuple((edge + run * t, -(gap + crown) * sqrt(1 - t * t))
                     for t in (i / 16 for i in range(17)))

    weld = (*reversed(side_cap(left, left_toe, lh, lc)),
            (root_left, -gap), (root_right, -gap),
            *side_cap(right, right_toe, rh, rc))
    return plate, member, tuple(dict.fromkeys(weld))


def draw_t_section(canvas, points, geometry):
    plate, member, weld = geometry
    for polygon, fill in ((plate, "#fff"), (member, "#f1f5f9"), (weld, "#dbeafe")):
        canvas.create_polygon(*points(*polygon), fill=fill, outline="#475569")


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

    @staticmethod
    def butt_shoulder_prefix(chain):
        slopes = [not isclose(a[1], b[1], abs_tol=1e-9) for a, b in zip(chain, chain[1:])]
        shoulder = next((i for i in range(len(slopes) - 1, -1, -1) if slopes[i]), None)
        if shoulder is None:
            return chain
        while shoulder > 0 and slopes[shoulder - 1]:
            shoulder -= 1
        return chain[:shoulder + 1]

    def butt_top_bounds(self, outer_height):
        if self.manual_outer:
            return self.manual_outer[0][0], self.manual_outer[-1][0]
        left, _ = self.members()
        x = self.butt_shoulder_prefix(left.top)[-1][0]
        if outer_height and x == 0:
            x = max(left.top[0][0], -2.0)
        return x, -x

    def filled_butt_joint(self, outer_height, root_height):
        left, right = self.members()

        def joined_chain(chain, bulge):
            # Find the inner bevel shoulder, stepping over any flat root land.
            prefix = self.butt_shoulder_prefix(chain)
            x, depth = prefix[-1]
            if bulge and prefix is chain and x == 0:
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
            if x == left:
                return a
            if x == right:
                return b
            if left < x < right:
                return a + (b - a) * ((x - left) / (right - left))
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


def surface_hit(origin, vector, depth, incline, edge, cap=None, vertices=None, *, left_incline=0):
    """Find the first forward intersection with the two plate segments."""
    x, y = origin
    dx, dy = vector
    hits = []
    left_edge, right_edge = (-edge, depth - left_incline * edge), (edge, depth - incline * edge)
    if vertices is None:
        vertices = ([left_edge, *cap_vertices(*cap, incline=incline, left_incline=left_incline), right_edge] if cap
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


def fusion_line_hits(entry, end, surface, thickness, weld):
    """Return the first crossing on each nominal fusion line, in ray order."""
    _, angle, root, gap, _, _ = weld
    shoulder = thickness - root
    half_gap = gap / 2
    lip = half_gap + shoulder * tan(radians(angle))
    dx, dy = end[0] - entry[0], end[1] - entry[1]
    hits = {}
    for sign, side in ((-1, "좌측"), (1, "우측")):
        top_x, root_x = sign * lip, sign * half_gap
        root_surface = surface(root_x)
        face = ((top_x, surface(top_x)), (root_x, root_surface + shoulder),
                (root_x, root_surface + thickness))
        for a, b in zip(face, face[1:]):
            ex, ey = b[0] - a[0], b[1] - a[1]
            cross = dx * ey - dy * ex
            if abs(cross) < 1e-9:
                continue
            ax, ay = a[0] - entry[0], a[1] - entry[1]
            along_ray = (ax * ey - ay * ex) / cross
            along_face = (ax * dy - ay * dx) / cross
            if 0 <= along_ray <= 1 and 0 <= along_face <= 1:
                hits[side] = min(along_ray, hits.get(side, 1))
    return {side: (entry[0] + distance * dx, entry[1] + distance * dy)
            for side, distance in sorted(hits.items(), key=lambda hit: hit[1])}


def weld_center_hit(entry, end, surface, thickness):
    dx = end[0] - entry[0]
    if abs(dx) < 1e-9:
        return None
    t = -entry[0] / dx
    if 0 <= t <= 1:
        y = entry[1] + t * (end[1] - entry[1])
        if surface(0) <= y <= surface(0) + thickness:
            return 0., y
    return None


def mixed_return_display_depth(depth, longitudinal_speed, shear_speed):
    """Longitudinal depth readout for equal-length longitudinal-out/shear-back legs."""
    if not all(isfinite(value) and value > 0 for value in (longitudinal_speed, shear_speed)):
        return None
    return depth * (1 + longitudinal_speed / shear_speed) / 2


def measured_echo_section(records, specimen, scan_z):
    return [(key, record) for key, record in records.items()
            if record["specimen"] == specimen and isclose(record["scan_z"], scan_z, abs_tol=.01)]


def measured_echo_record(key, number, basis, reading, amplitude, verification):
    specimen, _, scan_z, direction, _, angle, entry, end, *_ = key
    dx, dy = end[0] - entry[0], end[1] - entry[1]
    depth = reading if basis == "표시 깊이 (mm)" else reading * dy / hypot(dx, dy)
    return dict(number=number, basis=basis, value=reading, amplitude=amplitude, depth=depth,
                x=entry[0] + depth * dx / dy, direction=direction, scan_z=scan_z, specimen=specimen,
                angle=angle, on_first_leg=depth <= end[1], verification=dict(verification))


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
               reverse_elements=False, wedge=WedgeProfile(), caps=(None, None), outline=None,
               *, include_sweep_edges=False, left_incline=0, direct_only=False):
    direct_only = direct_only or wedge.direct_preview
    if outline and outline.butt_gap is not None:
        if kind == "TOFD":
            return
        outline = outline.member_at(position + direction * (wedge.rear + WEDGE_FRONT) / 2)

    def local(u, depth):
        x = position + direction * u
        surface = PlateOutline.height(outline.top, x) if outline else plate_surface(x, incline, left_incline)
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
        middle = sweep[len(sweep) // 2]
        if include_sweep_edges:
            angles = tuple(dict.fromkeys((sweep[0], middle, sweep[-1])))
        else:
            angles = (middle,) if representative else sweep
        reversed_order = element_order(beamset, reverse_elements)
        start = beam_entry_offset(beamset, pitch, element_count, reversed_order)
        beam_color = beamset_color(index, color)
        center = aperture_center(beamset, element_count, reversed_order) / max(1, element_count - 1)
        source = local(*wedge.transducer_point(center, pitch, element_count))
        for angle in angles:
            if wedge.centered_entry:
                front_distance = wedge.length / 2 if beamset.use_refraction else -beamset.entry_offset
                contact = WEDGE_FRONT - front_distance
                if not wedge.rear <= contact <= WEDGE_FRONT:
                    continue
                entry = local(contact, 0)
                slope = -incline if entry[0] > 0 else left_incline
                if outline:
                    segment = next(((a, b) for a, b in zip(outline.top, outline.top[1:])
                                    if a[0] <= entry[0] <= b[0]), None)
                    if segment is None:
                        continue
                    a, b = segment
                    slope = (b[1] - a[1]) / (b[0] - a[0])
                elif abs(entry[0]) > edge:
                    continue
                vectors = interface_vectors(angle, direction, slope, wedge_speed, part_speed)
                if vectors is None:
                    continue
                incident, vector, _ = vectors
                housing_depth = min(16.0, wedge.height) * 0.55
                distance = housing_depth / max(0.01, incident[1] - slope * incident[0])
                horizontal = direction * incident[0]
                if abs(horizontal) > 1e-9:
                    available = contact - wedge.rear if horizontal > 0 else WEDGE_FRONT - contact
                    distance = min(distance, 0.9 * available / abs(horizontal))
                source = (entry[0] - distance * incident[0], entry[1] - distance * incident[1])
            elif beamset.use_refraction and outline:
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
                slope = -incline if position > 0 else left_incline
                vectors = interface_vectors(angle, direction, slope, wedge_speed, part_speed)
                if vectors is None:
                    continue
                incident, vector, _ = vectors
                interface = surface_hit(source, incident, 0, incline, edge, left_incline=left_incline)
                if interface is None or not isclose(interface[2], slope, abs_tol=1e-9):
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
            if kind == "일반 UT":
                path = UtRayPath(source, entry)
                current = entry
                skip = 0.5 if direct_only else beamset.ut_skip
                for leg in range(1, 2 if direct_only else 4):
                    remaining = 2 * skip - (leg - 1)
                    if remaining <= 0:
                        break
                    if outline:
                        hit = custom_hit(current, vector)
                        face_hit = hit[:3] if hit and hit[3] != "side" else None
                    else:
                        lower = leg % 2 == 1
                        face_hit = surface_hit(current, vector, thickness if lower else 0,
                                               incline, edge, caps[1 if lower else 0], left_incline=left_incline)
                    if face_hit is None:
                        side = side_exit(current, vector)
                        if remaining < 1 and not outline:
                            extended = surface_hit(current, vector, thickness, incline, 1e6, caps[1],
                                                   left_incline=left_incline)
                            if extended and remaining * extended[0] < hypot(side[0] - current[0], side[1] - current[1]):
                                end = tuple(a + remaining * (b - a) for a, b in zip(current, extended[1]))
                                path.append(end)
                                path.skip_marks.append((end, skip))
                                break
                        if side != current and (not outline or hit):
                            path.append(side)
                        break
                    _, end, slope = face_hit
                    if remaining < 1:
                        end = tuple(a + remaining * (b - a) for a, b in zip(current, end))
                    path.append(end)
                    path.skip_marks.append((end, min(leg / 2, skip)))
                    current, vector = end, reflected_vector(vector, slope)
                yield beam_color, path
                continue
            if outline:
                hit = custom_hit(entry, vector)
                if not hit:
                    continue
                _, end, slope, face = hit
                path = [source, entry, end]
                if face == "bottom" and not direct_only:
                    after = custom_hit(end, reflected_vector(vector, slope))
                    if after:
                        path.append(after[1])
                yield beam_color, PaRayPath(path, index, angle, face)
                continue
            backwall = surface_hit(entry, vector, thickness, incline, edge, caps[1], left_incline=left_incline)
            if backwall is None:
                yield beam_color, PaRayPath([source, entry, side_exit(entry, vector)], index, angle, "side")
                continue
            _, bounce, slope = backwall
            if direct_only:
                yield beam_color, PaRayPath([source, entry, bounce], index, angle, "bottom")
                continue
            outgoing = reflected_vector(vector, slope)
            top = surface_hit(bounce, outgoing, 0, incline, edge, caps[0], left_incline=left_incline)
            end = top[1] if top else side_exit(bounce, outgoing)
            yield beam_color, PaRayPath([source, entry, bounce, end], index, angle, "bottom")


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
    thickness = clamp(read_float(piece_elem, "Thickness", 10.0), 5.0, MAX_PIECE_THICKNESS)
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
                                           first_element=first_el, aperture=aperture,
                                           beam_count=clamp(num_beams, 1, 801)
                                           if stop > start and (bs_elem.get("NumBeams") or beam_angles) else None,
                                           zone_name=bs_elem.get("ZoneName", "")[:120],
                                           focus_length=clamp(read_float(bs_elem, "FocusLength", 0.0), 0.0, 1000000.0),
                                           gate_start=clamp(read_float(bs_elem, "GateStart", 0.0), 0.0, 1000000.0),
                                           gate_length=clamp(read_float(bs_elem, "GateLength", 0.0), 0.0, 1000000.0),
                                           gate2_length=clamp(read_float(bs_elem, "Gate2Length", 0.0), 0.0, 1000000.0))))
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
        "version": PROJECT_VERSION,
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
        self.show_scene_beams = tk.BooleanVar(value=True)
        self.show_pa_entries = tk.BooleanVar(value=True)
        self.show_pa_focus = tk.BooleanVar(value=True)
        self.show_virtual_ascan = tk.BooleanVar(value=True)
        self.show_ascan_noise_example = tk.BooleanVar(value=False)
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
        self.angle_checks = {}
        self.ascan_reference_selection = {}
        self.measured_echoes = {}
        self.next_measured_echo = 1
        self.angle_readouts = {}
        self.focus_law_previews = {}
        self.piece_outline = None
        self.t_dimensions = tuple(value for _, value in T_DIMENSIONS)
        self.t_full_penetration = False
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
        view_menu.add_checkbutton(label="PA 초점 표시", variable=self.show_pa_focus, command=self.draw)
        view_menu.add_command(label="3D 측면 보기", command=self.side_view)
        view_menu.add_command(label="실측 지시·검증 기록…",
                              command=lambda: self.show_measured_echo_list(list(self.measured_echoes.items())))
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
        probe_button = ttk.Menubutton(header, text="탐촉자 추가")
        probe_menu = tk.Menu(probe_button, tearoff=False)
        dual_menu = tk.Menu(probe_menu, tearoff=False)
        for label in PROBE_KINDS:
            if label in ("PA", "듀얼 PA"):
                parent = dual_menu if label == "듀얼 PA" else probe_menu
                side_menu = tk.Menu(parent, tearoff=False)
                for side_label, side in (("좌측 상면", -1), ("우측 상면", 1)):
                    side_menu.add_command(
                        label=side_label,
                        command=lambda kind=label, placement=side: self.add_probe_type(kind, placement_side=placement),
                    )
                if label == "듀얼 PA":
                    dual_menu.add_cascade(label="일반 듀얼 PA", menu=side_menu)
                    probe_menu.add_cascade(label=label, menu=dual_menu)
                else:
                    probe_menu.add_cascade(label=label, menu=side_menu)
            else:
                command = self.choose_ut_probe if label == "일반 UT" else lambda kind=label: self.add_probe_type(kind)
                probe_menu.add_command(label=label, command=command)
        a27_menu = tk.Menu(dual_menu, tearoff=False)
        for name, wedge in (("평면 DNCR", A27_DNCR_WEDGE), ("평면 FD15", A27_FD15_WEDGE)):
            side_menu = tk.Menu(a27_menu, tearoff=False)
            for label, side in (("좌측 상면", -1), ("우측 상면", 1)):
                side_menu.add_command(label=label, command=lambda side=side, wedge=wedge: self.add_a27_flat(side, wedge))
            a27_menu.add_cascade(label=name, menu=side_menu)
        dual_menu.add_cascade(label="A27 DMA", menu=a27_menu)
        probe_menu.add_separator()
        t_probe_menu = tk.Menu(probe_menu, tearoff=False)
        for label, side in (("좌측 수직면", 1), ("우측 수직면", -1), ("좌우 수직면", None)):
            t_probe_menu.add_command(label=label, command=lambda side=side: self.place_t_probes(side))
        probe_menu.add_cascade(label="T형 · 수직면 PA 배치", menu=t_probe_menu)
        probe_button.configure(menu=probe_menu)
        probe_button.pack(side="left", padx=(4, 0))
        ttk.Checkbutton(header, text="탐촉자 표시", variable=self.show_probes, command=self.draw).pack(side="left", padx=4)
        ttk.Checkbutton(header, text="3D 빔 표시", variable=self.show_scene_beams,
                        command=self.draw_scene).pack(side="left", padx=4)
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
        ttk.Checkbutton(drawing_bar, text="PA 입사점", variable=self.show_pa_entries, command=self.draw).pack(
            side="left", padx=5)
        ttk.Checkbutton(drawing_bar, text="가상 A스캔", variable=self.show_virtual_ascan, command=self.draw).pack(
            side="left", padx=5)
        ttk.Checkbutton(drawing_bar, text="조직 잡음 예시", variable=self.show_ascan_noise_example,
                        command=self.draw).pack(side="left", padx=5)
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
        self.scene.bind("<ButtonPress-1>", self.scene_click)
        self.scene.bind("<B1-Motion>", self.scene_drag)
        self.scene.bind("<ButtonRelease-1>", self.finish_annotation_drag)
        self.scene.bind("<Motion>", self.preview_scene_annotation)
        self.scene.bind("<Leave>", self.clear_crosshair)
        self.scene.bind("<ButtonPress-3>", self.start_orbit)
        self.scene.bind("<B3-Motion>", self.orbit)
        self.annotations[self.scene] = []
        self.scene_annotation_projection = None
        self.scene.bind("<MouseWheel>", self.scene_wheel)
        self.scene.bind("<Button-4>", self.scene_wheel)
        self.scene.bind("<Button-5>", self.scene_wheel)
        self.settings = tk.Text(tabs, wrap="none", state="disabled")
        tabs.add(self.settings, text="파일 설정")
        self.view_zoom = {view: 1.0 for view in (self.canvas, self.plan, self.scene)}
        self.tabs = tabs
        self.probes = []
        self.selected_ut = None
        self.ut_catalog = list(DEFAULT_UT_CATALOG)
        self.ut_serials = DEFAULT_UT_SERIALS
        self.editing_beamset = None
        self.transducer_catalog = {
            f"Olympus / Evident · {name}": dict(zip(TRANSDUCER_COLUMNS,
                map(str, ("Olympus / Evident", name, frequency, elements, pitch,
                          BEAMTOOL_ELEMENT_WIDTHS.get(name, ""), passive_width))))
            for name, (frequency, elements, pitch, passive_width) in OLYMPUS_PROBES.items()
        }
        for model in ZETEC_PRESETS:
            record = dict(zip(TRANSDUCER_COLUMNS, map(str, ("Zetec", *model))))
            self.transducer_catalog[f"Zetec · {model[0]}"] = record
        self.thickness = tk.DoubleVar(value=15.87)
        self.piece_shape = tk.StringVar(value="평판")
        self.custom_slope_angle = 0.0
        self.left_slope_angle = 0.0
        self.direct_only = False
        self.direct_access = (None, None)
        self.direct_longitudinal = False
        self.piece_length = tk.DoubleVar(value=310)
        self.piece_width = tk.DoubleVar(value=200)
        self.pipe_od = tk.DoubleVar(value=DEFAULT_PIPE_OD)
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
        self.slider(self.thickness_slider, "판 두께 (mm)", self.thickness, 5, MAX_PIECE_THICKNESS,
                    on_change=self.refresh_probe_mounts)
        self.pipe_dimensions_label = ttk.Label(thickness_panel, padding=(0, 6))
        self.pipe_dimensions_label.grid(row=0, column=0, sticky="ew")
        self.pipe_dimensions_label.grid_remove()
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
            index_count = len(self.ut_entry_probes())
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
            self.coordinate_axis.configure(text="Z (mm)" if self.tabs.select() in (str(self.plan), str(self.scene)) else "Y (mm)")
        tool = self.draw_tool.get()
        label = "도형을 클릭해 선택 · 끌어서 이동" if tool == "선택" else "문자를 놓을 위치를 클릭" if tool == "문자" else "시작점과 끝점을 클릭"
        if tool == "화면 이동":
            label = "도면을 마우스로 끌어 이동"
        elif tool == "시험체 외곽선":
            label = "좌클릭으로 연결 · 우클릭으로 현재 선 마감"
        self.drawing_status.configure(text=label)

    def annotation_point(self, event):
        if event.widget is self.scene:
            ox, oy, ax, ay, bx, by, _ = self.scene_annotation_projection
            dx, dy = event.x - ox, event.y - oy
            det = ax * by - ay * bx
            x, y = (dx * by - dy * bx) / det, (ax * dy - ay * dx) / det
            if self.snap_drawing.get():
                x, y = round(x), round(y)
            return x, y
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
        if not self.ortho_drawing.get() or tool not in ("선", "거리 치수", "결함선"):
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
        if canvas is not self.scene and (canvas not in self.annotation_views or event.x < 36 or event.y < 27):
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
            previous_ut = self.selected_ut
            self.selected_ut = None
            self.annotation_selection = None
            for item in reversed(canvas.find_overlapping(event.x - 4, event.y - 4, event.x + 4, event.y + 4)):
                item_tags = canvas.gettags(item)
                tag = next((tag for tag in item_tags if tag.startswith("ut_select_")), None)
                if tag:
                    self.selected_ut = int(tag.rsplit("_", 1)[1])
                    self.draw()
                    return
                tag = next((tag for tag in item_tags if tag.startswith("annotation_index_")), None)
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
            if previous_ut is not None:
                self.draw()
            else:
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
            start = self.annotation_start[1]
            value = ""
            if tool == "거리 치수":
                point = self.ask_dimension_endpoint(start, point)
                if point is None:
                    return
            elif tool == "결함선":
                point = self.ask_defect_endpoint(start, point)
                if point is None:
                    return
                value = self.ask_defect_style(canvas)
                if value is None:
                    return
            annotation = (tool, start, point, value)
        notes = self.annotations[canvas]
        self.annotation_history.append((canvas, notes[:]))
        if tool == "거리 치수":
            selected = (self.annotation_selection[1] if self.annotation_selection
                        and self.annotation_selection[0] is canvas else None)
            defect_index = self.dimension_defect(notes, start, point, selected=selected)
            if defect_index is not None:
                defect = notes[defect_index]
                notes[defect_index] = self.resized_defect(defect, hypot(point[0] - start[0], point[1] - start[1]))
                annotation = (tool, start, point, f"defect:{defect.uid}")
        notes.append(Drawing(annotation))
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
        if self.piece_shape.get() == PIPE_SHAPE:
            self.piece_length.set(min(1000, max(160, self.piece_length.get())))
            self.thickness.set(min(MAX_PIECE_THICKNESS, max(5, self.thickness.get())))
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
            top = ((left, left * self.piece_left_incline()), (0, 0), (right, -right * self.piece_incline()))
            _, angle, root, gap, upper, _ = self.weld
            if upper > 0:
                toe = gap / 2 + (self.thickness.get() - root) * tan(radians(angle)) + self.cap_overlaps[0]
                blocked = (-toe, toe)
            if self.piece_shape.get() == T_SHAPE:
                _, _, weld = self.current_t_section()
                blocked = (min(x for x, _ in weld), max(x for x, _ in weld))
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
        if canvas is self.scene:
            ox, oy, ax, ay, bx, by, depth_scale = self.scene_annotation_projection
            a, b = ox + ax * x1 + bx * y1, oy + ay * x1 + by * y1
            c, d = ox + ax * x2 + bx * y2, oy + ay * x2 + by * y2
        else:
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
        elif kind == "결함선":
            width, _, depth = (value or "3").partition(":")
            shift = float(depth or 0) * depth_scale if canvas is self.scene else 0
            canvas.create_line(a, b + shift, c, d + shift, fill="#dc2626", width=float(width), tags=tags,
                               dash=(4, 2) if color == "#d97706" else ())
        else:
            dimension = kind == "거리 치수"
            shift = 0
            if dimension and canvas is self.scene:
                notes = getattr(self, "annotations", {}).get(canvas, ())
                defect_index = self.linked_defect(notes, value)
                if defect_index is not None:
                    _width, separator, depth = (notes[defect_index][3] or "").partition(":")
                    if separator:
                        shift = float(depth or 0) * depth_scale
            canvas.create_line(a, b + shift, c, d + shift, fill=color, width=2,
                               arrow="both" if dimension else "none", tags=tags)
            if dimension:
                canvas.create_text((a + c) / 2, (b + d) / 2 + shift - 7, anchor="s",
                                   text=f"{hypot(x2 - x1, y2 - y1):.2f} mm", fill=color, tags=tags)
            elif kind == "선":
                self.draw_slope_angle(canvas, (a, b), (c, d), tags, show_axes=True)

    def render_annotations(self, canvas):
        self.update_resize_button()
        canvas.delete("annotation")
        canvas.delete("auto_reinforcement")
        if canvas is self.scene and self.scene_annotation_projection is None:
            return
        self.sync_dimensioned_defects(canvas)
        for index, annotation in enumerate(self.annotations[canvas]):
            color = "#d97706" if self.annotation_selection == (canvas, index) else "#0f4c81"
            self.paint_annotation(canvas, annotation, color, ("annotation", f"annotation_index_{index}"))
        if canvas is self.canvas and self.show_auto_reinforcement.get() and self.piece_shape.get() != T_SHAPE:
            self.draw_reinforcement(canvas)
        if canvas is self.canvas:
            canvas.delete("side_probe")
            ox, oy, scale, _ = self.annotation_views[canvas]
            self.draw_side_probes(canvas, lambda *vertices: [pixel for x, y in vertices
                                                            for pixel in (ox + x * scale, oy + y * scale)])

    def section_face_records(self):
        if self.piece_shape.get() == T_SHAPE:
            plate, member, _ = self.current_t_section()
            yield "t-section-base", plate
            yield "t-section-upright", member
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
                editable = kind in ("사각형", "결함선") or (kind in ("선", "거리 치수") and start != end)
                if kind == "연결선":
                    xs, ys = zip(*vertices)
                    editable = min(xs) < max(xs) and min(ys) < max(ys)
        self.resize_button.state(["!disabled" if editable else "disabled"])

    def ask_defect_endpoint(self, start, end):
        x, y = start
        dx, dy = end[0] - x, end[1] - y
        current_length = hypot(dx, dy)
        if not current_length:
            self.drawing_status.configure(text="결함선 방향을 정할 수 있도록 다른 끝점을 클릭하세요.")
            return None
        length = simpledialog.askfloat("결함 길이", "실측 결함 길이 (mm)", parent=self.root,
                                       initialvalue=round(current_length, 2), minvalue=0.01, maxvalue=10000)
        if length is None or not isfinite(length):
            return None
        return x + dx * length / current_length, y + dy * length / current_length

    def ask_dimension_endpoint(self, start, end):
        x, y = start
        dx, dy = end[0] - x, end[1] - y
        current_length = hypot(dx, dy)
        if not current_length:
            self.drawing_status.configure(text="치수선 방향을 정할 수 있도록 다른 끝점을 클릭하세요.")
            return None
        length = simpledialog.askfloat("치수 길이", "표시할 정확한 길이 (mm)", parent=self.root,
                                       initialvalue=round(current_length, 2), minvalue=0.01, maxvalue=10000)
        if length is None or not isfinite(length):
            return None
        return x + dx * length / current_length, y + dy * length / current_length

    @staticmethod
    def resized_defect(defect, length):
        kind, (x1, y1), (x2, y2), value = defect
        current = hypot(x2 - x1, y2 - y1)
        if kind != "결함선" or current <= 1e-9 or length <= 0:
            return defect
        scale = length / current
        end = x1 + (x2 - x1) * scale, y1 + (y2 - y1) * scale
        return Drawing((kind, (x1, y1), end, value), defect.uid)

    @staticmethod
    def nearby_defect(notes, start, end, selected=None):
        if selected is not None and 0 <= selected < len(notes) and notes[selected][0] == "결함선":
            return selected
        dx, dy = end[0] - start[0], end[1] - start[1]
        length = hypot(dx, dy)
        if length <= 1e-9:
            return None
        ux, uy = dx / length, dy / length
        midpoint = ((start[0] + end[0]) / 2, (start[1] + end[1]) / 2)
        candidates = []
        for index, (kind, a, b, _value) in enumerate(notes):
            if kind != "결함선":
                continue
            fx, fy = b[0] - a[0], b[1] - a[1]
            defect_length = hypot(fx, fy)
            if defect_length <= 1e-9 or abs(fx * uy - fy * ux) / defect_length > sin(radians(15)):
                continue
            defect_midpoint = ((a[0] + b[0]) / 2, (a[1] + b[1]) / 2)
            mx, my = defect_midpoint[0] - midpoint[0], defect_midpoint[1] - midpoint[1]
            perpendicular = abs(mx * uy - my * ux)
            along = abs(mx * ux + my * uy)
            score = perpendicular + max(0, along - (length + defect_length) / 2)
            if perpendicular <= max(30.0, length) and score <= max(50.0, length * 2):
                candidates.append((score, index))
        return min(candidates)[1] if candidates else None

    @staticmethod
    def linked_defect(notes, value):
        if not isinstance(value, str) or not value.startswith("defect:"):
            return None
        uid = value.partition(":")[2]
        return next((index for index, note in enumerate(notes)
                     if note.uid == uid and note[0] == "결함선"), None)

    @classmethod
    def dimension_defect(cls, notes, start, end, value="", selected=None):
        linked = cls.linked_defect(notes, value)
        if linked is not None:
            return linked
        nearby = cls.nearby_defect(notes, start, end, selected)
        if nearby is not None:
            return nearby
        defects = [index for index, note in enumerate(notes) if note[0] == "결함선"]
        return defects[0] if len(defects) == 1 else None

    def sync_dimensioned_defects(self, canvas):
        notes = self.annotations[canvas]
        for dimension_index, note in enumerate(tuple(notes)):
            kind, start, end, value = note
            if kind != "거리 치수":
                continue
            defect_index = self.dimension_defect(notes, start, end, value)
            if defect_index is None:
                continue
            defect = notes[defect_index]
            link = f"defect:{defect.uid}"
            if value != link:
                notes[dimension_index] = Drawing((kind, start, end, link), note.uid)
            length = hypot(end[0] - start[0], end[1] - start[1])
            notes[defect_index] = self.resized_defect(defect, length)

    def ask_defect_style(self, canvas, value="3"):
        width, _, depth = value.partition(":")
        if canvas is self.scene:
            depth = simpledialog.askfloat("결함선 깊이", "윗면에서 아래로 잰 깊이 (mm)", parent=self.root,
                                          initialvalue=float(depth or 0), minvalue=0, maxvalue=self.thickness.get())
            if depth is None:
                return None
        width = simpledialog.askfloat("결함선 굵기", "화면에서의 선 굵기 (px)", parent=self.root,
                                      initialvalue=float(width), minvalue=1, maxvalue=30)
        if width is None:
            return None
        return f"{width}:{depth}" if canvas is self.scene else str(width)

    def resize_annotation(self):
        selection = self.annotation_selection
        if selection is None or self.tabs.select() != str(selection[0]):
            self.drawing_status.configure(text="선택 도구로 선, 연결선 또는 사각형을 먼저 선택하세요.")
            return
        canvas, index = selection
        kind, (x1, y1), (x2, y2), vertices = self.annotations[canvas][index]
        if kind == "결함선":
            end = self.ask_defect_endpoint((x1, y1), (x2, y2))
            if end is None:
                return
            value = self.ask_defect_style(canvas, vertices)
            if value is not None:
                notes = self.annotations[canvas]
                self.annotation_history.append((canvas, notes[:]))
                notes[index] = Drawing((kind, (x1, y1), end, value), notes[index].uid)
                self.render_annotations(canvas)
            return
        if kind not in ("선", "거리 치수", "연결선", "사각형"):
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
        dimensions = (("길이 (mm)", line_length),) if kind in ("선", "거리 치수") else (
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
            if kind in ("선", "거리 치수"):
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
            data = vertices if kind == "거리 치수" else ""
            if kind == "거리 치수" and self.linked_defect(self.annotations[canvas], data) is None:
                defect_index = self.dimension_defect(self.annotations[canvas], start, end, data)
                if defect_index is not None:
                    data = f"defect:{self.annotations[canvas][defect_index].uid}"
            if kind == "연결선":
                data = tuple((x + (px - x) * length / (x2 - x1), y + (py - y) * height / (y2 - y1))
                             for px, py in vertices)
                start, end = data[0], data[-1]
            source = self.annotations[canvas][index]
            self.annotations[canvas][index] = Drawing((kind, start, end, data), getattr(source, "uid", None))
            defect_index = self.linked_defect(self.annotations[canvas], data)
            if defect_index is not None:
                defect = self.annotations[canvas][defect_index]
                self.annotations[canvas][defect_index] = self.resized_defect(defect, values[0])
            self.render_annotations(canvas)
            dialog.destroy()

        if kind in ("선", "거리 치수"):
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

    def choose_ut_probe(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("일반 UT 탐촉자 추가")
        dialog.transient(self.root)
        dialog.resizable(False, False)
        form = ttk.Frame(dialog, padding=14)
        form.pack(fill="both", expand=True)
        models = {model: angle for angle, model in MWB_PRESETS.items()}
        imported = {}
        tks = "TKS · 사용자 지정"
        custom = "일반 UT · 사용자 지정"
        ttk.Label(form, text="탐촉자 모델").pack(anchor="w")
        picker = ttk.Combobox(form, values=(*models, tks, custom), state="readonly", width=29)
        picker.pack(fill="x", pady=(4, 8))
        picker.current(0)
        specs = ttk.Label(form, wraplength=285, justify="left")
        specs.pack(anchor="w", pady=(0, 10))
        ttk.Label(form, text="시리얼 번호 (선택 또는 직접 입력)").pack(anchor="w")
        serial_picker = ttk.Combobox(form, width=29)
        serial_picker.pack(fill="x", pady=(4, 10))
        ttk.Label(form, text="배치 방향").pack(anchor="w")
        side_picker = ttk.Combobox(form, values=("좌측", "우측"), state="readonly", width=29)
        side_picker.pack(fill="x", pady=(4, 10))
        side_picker.current(len(self.probes) % 2)

        def update_options():
            imported.clear()
            def model_order(row):
                model, angle, _ = row
                group = 0 if model in models else 1 if model.startswith("MWB") else 2 if model.startswith("TKS") else 3
                return group, angle, model

            for model, angle, sites in sorted(self.ut_catalog, key=model_order):
                imported[f"{model} ({angle:g}°) · 장비 목록"] = (model, angle, sites)
            imported_models = {(model, angle) for model, angle, _ in imported.values()}
            options = (*(model for model, angle in models.items() if (model, angle) not in imported_models),
                       *imported, tks, custom)
            picker.configure(values=options)
            if picker.get() not in options:
                picker.current(0)

        def update_specs(_event=None):
            selected = picker.get()
            angle = models.get(selected)
            model = selected
            if selected in imported:
                model, angle, sites = imported[selected]
                details = "4 MHz · 단일 소자 8 × 9 mm" if models.get(model) == angle else "외형·출사점은 추가 후 교정값을 입력하세요."
                specs.configure(text=f"굴절각 {angle:g}° · 등록 장소 {sites or '미기재'}\n{details}")
            elif angle is not None:
                specs.configure(text=f"굴절각 {angle}° · 4 MHz · 단일 소자 8 × 9 mm")
            else:
                specs.configure(text="기본 굴절각 55° · 단일 소자\n주파수와 소자 치수는 추가 후 설정에서 입력하세요.")
            serial_picker.configure(values=self.ut_serials.get((model, angle), ()))
            serial_picker.set("")

        def add():
            selected = picker.get()
            model, angle, _ = imported.get(selected, (None, None, None))
            preset = models.get(selected) if model is None else angle if models.get(model) == angle else None
            serial = serial_picker.get().strip()
            side = -1 if side_picker.get() == "좌측" else 1
            dialog.destroy()
            self.add_probe_type("일반 UT", mwb_angle=preset, tks=selected == tks,
                                catalog_probe=(model, angle) if model is not None and preset is None else None,
                                serial_number=serial, placement_side=side)

        def import_catalog():
            filename = filedialog.askopenfilename(parent=dialog, title="장비 참조 목록 가져오기",
                                                   filetypes=(("장비 참조 목록", "*.gs *.json"),))
            if not filename:
                return
            try:
                self.ut_catalog = read_ut_catalog(Path(filename))
            except (OSError, ValueError) as error:
                messagebox.showerror("장비 목록 가져오기", str(error), parent=dialog)
                return
            self.ut_serials = {}
            update_options()
            picker.set(next(iter(imported)))
            update_specs()

        actions = ttk.Frame(form)
        actions.pack(fill="x")
        ttk.Button(actions, text="장비 목록 가져오기…", command=import_catalog).pack(side="left", padx=(0, 8))
        ttk.Button(actions, text="추가", command=add).pack(side="right")
        ttk.Button(actions, text="취소", command=dialog.destroy).pack(side="right", padx=(0, 8))
        picker.bind("<<ComboboxSelected>>", update_specs)
        dialog.bind("<Return>", lambda _event: add())
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        update_options()
        update_specs()
        dialog.grab_set()
        picker.focus_set()

    def add_probe_type(self, kind, *, mwb_angle=None, tks=False, catalog_probe=None, serial_number="", placement_side=None):
        self.show_probes.set(True)
        if kind == "TOFD":
            self.add_probe(kind, -45, "송신")
            self.add_probe(kind, 45, "수신")
        else:
            position = 40 * placement_side if placement_side is not None else -40 if len(self.probes) % 2 == 0 else 40
            self.add_probe(kind, position, mwb_angle=mwb_angle, tks=tks, catalog_probe=catalog_probe,
                           serial_number=serial_number, placement_side=placement_side)
        self.draw()

    def add_a27_flat(self, side, wedge):
        probe = self.add_probe("듀얼 PA", 40 * side, placement_side=side, a27_wedge=wedge)
        if probe is None:
            return
        self.show_probes.set(True)
        self.tabs.select(self.canvas)
        self.draw()
        self.drawing_status.configure(text=f"A27 종파 직사빔 · 시험체 종파 음속 {self.compression.get():g} mm/µs")

    def clear_probes(self):
        for card in self.probe_controls.winfo_children():
            card.destroy()
        self.probes.clear()
        self.selected_ut = None
        self.mount_controls.clear()
        self.angle_checks.clear()
        self.ascan_reference_selection.clear()
        self.measured_echoes.clear()
        self.next_measured_echo = 1
        self.angle_readouts.clear()
        self.focus_law_previews.clear()
        self.side_placement = None
        self.editing_beamset = None
        self.next_probe = 1

    def add_probe(self, kind, position, role="", saved=None, *, mwb_angle=None, tks=False,
                  catalog_probe=None, serial_number="", placement_side=None, a27_wedge=None):
        if not self.probes and saved is None:
            self.next_probe = 1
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
        hardware["serial_number"] = serial_number
        if kind == "일반 UT":
            # Schematic single-element angle probe, not a model-specific dimensioned drawing.
            hardware.update(elements=1, pitch=10.0, element_width=10.0, passive_width=10.0,
                            wedge_length=24.0, wedge_height=14.0, wedge_width=18.0)
            if mwb_angle is not None:
                hardware.update(transducer_part=MWB_PRESETS[mwb_angle], frequency=4.0,
                                pitch=8.0, element_width=8.0, passive_width=9.0,
                                wedge_height=22.0, wedge_width=14.0)
                beamsets = [Beamset(mwb_angle, mwb_angle, aperture=1, entry_offset=-12)]
            elif tks:
                hardware["transducer_part"] = "TKS"
            elif catalog_probe is not None:
                model, angle = catalog_probe
                hardware["transducer_part"] = model
                beamsets = [Beamset(angle, angle, aperture=1)]
        if kind == "PA":
            length, height, width = WEDGE_DIMENSIONS["SA2-N55S"]
            hardware.update(transducer_part="5L64-A2", wedge_part="SA2-N55S", wedge_width=width,
                            wedge_length=length, wedge_height=height)
            if saved is None:
                # Match the 15.88 scan plan profile and the reference beamset preview.
                hardware.update(wedge_length=DEFAULT_PA_WEDGE_LENGTH, wedge_height=43.0, angle=36.0,
                                use_element_origin=True, wedge_x=58.6, wedge_xt=10.0,
                                wedge_z=11.0, reverse_elements=True)
                beamsets = [Beamset(start=40, stop=70, step=1.0,
                                    first_element=11, aperture=32)]
        if a27_wedge is not None:
            hardware.update(A27_FLAT_PRESETS[a27_wedge])
            beamsets = [Beamset(start=40, stop=79, step=1, first_element=1, aperture=16)]
        if saved:
            hardware = saved["hardware"].copy()
            beamsets = saved["beamsets"][:]
            if kind == "일반 UT":
                if hardware["elements"] != 1:
                    hardware.update(pitch=10.0, element_width=10.0)
                hardware.update(elements=1, reverse_elements=False)
                beamsets = [replace(beam, stop=beam.start, first_element=1, aperture=1, reverse_elements=None)
                            for beam in beamsets[:1]] or [Beamset(55, 55, aperture=1)]
        if placement_side is not None:
            ranges = self.top_mount_ranges(direction, wedge_profile(hardware).length)
            choices = [(lo, min(hi, 0)) if placement_side < 0 else (max(lo, 0), hi) for lo, hi in ranges]
            choices = [(lo, hi) for lo, hi in choices if lo <= hi]
            if not choices:
                card.destroy()
                self.next_probe -= 1
                side_name = "좌측" if placement_side < 0 else "우측"
                messagebox.showinfo("상면 배치", f"{side_name}에 탐촉자를 놓을 연속 상면 길이가 부족합니다.", parent=self.root)
                return
            current = front_position.get()
            front_position.set(min((max(lo, min(hi, current)) for lo, hi in choices),
                                   key=lambda x: abs(x - current)))
        probe = (offset, enabled, color, direction, kind, label, scan_z, hardware, beamsets)
        self.probes.append(probe)
        if hardware["transducer_part"] == A27_DMA_PROBE and hardware["wedge_part"] in A27_FLAT_PRESETS:
            ttk.Button(card, text="A27 웨지 비교 · 송·수신 축…",
                       command=lambda: self.show_a27_transverse_axes(probe)).pack(anchor="w", pady=(0, 4))
        if kind == "일반 UT" and saved is None:
            self.selected_ut = id(hardware)

        def remove():
            records = [record_key for record_key in self.measured_echoes if record_key[0] == id(hardware)]
            if records and not messagebox.askyesno(
                    "탐촉자 삭제", f"이 탐촉자의 실측 지시와 검증 기록 {len(records)}개도 함께 삭제됩니다. 계속할까요?",
                    parent=self.root):
                return
            if self.selected_ut == id(hardware):
                self.selected_ut = None
            self.probes.remove(probe)
            self.mount_controls.pop(id(hardware), None)
            self.angle_checks.pop(id(hardware), None)
            self.ascan_reference_selection.pop(id(hardware), None)
            for record_key in records:
                del self.measured_echoes[record_key]
            self.angle_readouts.pop(id(hardware), None)
            self.focus_law_previews.pop(id(hardware), None)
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
        if kind == "일반 UT":
            ttk.Button(card, text="입사점 거리", command=lambda: self.select_ut_entry_distance(hardware)).pack(anchor="w", pady=(3, 0))
        reversed_order = tk.BooleanVar(value=hardware["reverse_elements"])

        def change_element_order():
            hardware["reverse_elements"] = reversed_order.get()
            self.draw()

        if kind != "일반 UT":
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
            show_wedge.set(hardware["show_wedge"])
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
        refresh_angle_check = (self.add_angle_check(card, hardware, beamsets)
                               if kind in ("PA", "듀얼 PA") else None)
        scan_row = ttk.Frame(card)
        scan_row.pack(fill="x", pady=(4, 0))
        self.probe_field(scan_row, "주사 위치 Z (mm)", scan_z, lambda: (0, self.piece_span()))
        if kind != "TOFD":
            beam_panel = ttk.Frame(card)
            beam_panel.pack(fill="x", pady=(5, 0))

            def refresh():
                if refresh_angle_check:
                    refresh_angle_check()
                card.configure(text=self.probe_display_label(kind, label, hardware, beamsets))
                for child in beam_panel.winfo_children():
                    child.destroy()
                if hardware["serial_number"]:
                    ttk.Label(beam_panel, text=f"S/N {hardware['serial_number']}").pack(anchor="w")
                for index, beamset in enumerate(beamsets):
                    caption = f"빔셋 {index + 1} · {beamset.start:g}°–{beamset.stop:g}° · 소자 {beamset.first_element}"
                    if beamset.zone_name:
                        caption += f" · {beamset.zone_name}"
                    if kind == "일반 UT":
                        path_label = "직사빔" if self.direct_only else f"{beamset.ut_skip:g}스킵"
                        caption = f"굴절각 {beamset.start:g}° · {path_label}"
                    beam_row = ttk.Frame(beam_panel)
                    beam_row.pack(fill="x")
                    tk.Label(beam_row, text="■", fg=beamset_color(index, color)).pack(side="left")
                    ttk.Button(beam_row, text=caption, command=lambda i=index: self.configure_beamset(
                        beamsets, i, refresh, hardware)).pack(side="left", fill="x", expand=True)
                if kind != "일반 UT":
                    ttk.Button(beam_panel, text="+ 빔셋 추가",
                               command=lambda: self.configure_beamset(beamsets, len(beamsets), refresh, hardware)).pack(fill="x")

            refresh()

        return probe

    def show_a27_transverse_axes(self, probe):
        offset, _, color, direction, _, label, _, hardware, beamsets = probe
        if (self.piece_shape.get() != "평판" or self.piece_outline or hardware.get("side_mount")
                or hardware["transducer_part"] != A27_DMA_PROBE or hardware["wedge_part"] not in A27_FLAT_PRESETS
                or not hardware["use_element_origin"] or not beamsets):
            messagebox.showinfo("A27 송·수신 축", "평판 상면의 A27 DMA · 평면 DNCR 또는 FD15 빔셋에서 사용할 수 있습니다.",
                                parent=self.root)
            return
        checked = self.angle_checks.get(id(hardware))
        index = checked[0] if checked and checked[0] < len(beamsets) else 0
        beamset = beamsets[index]
        angles = beamset.angles()
        initial = checked[1] if checked and checked[1] in angles else min(angles, key=lambda angle: abs(angle - 55))
        reversed_order = element_order(beamset, hardware["reverse_elements"])
        center = aperture_center(beamset, hardware["elements"], reversed_order) / max(1, hardware["elements"] - 1)
        thickness = self.thickness.get()
        part_speed = self.compression.get()
        edge = self.piece_length.get() / 2
        front = offset.get() + direction * WEDGE_FRONT
        comparisons = {}
        for wedge_part, preset in A27_FLAT_PRESETS.items():
            settings = hardware if wedge_part == hardware["wedge_part"] else {
                **hardware, **{key: value for key, value in preset.items()
                               if key.startswith("wedge_") or key in ("velocity", "angle", "use_element_origin")},
            }
            profile = wedge_profile(settings)
            _, source_depth = profile.transducer_point(center, settings["pitch"], settings["elements"])
            fits = any(low - 1e-8 <= front <= high + 1e-8 for low, high in self.top_mount_ranges(direction, profile.length))
            rays = {ray.angle: ray for _, ray in probe_rays(
                offset.get(), direction, "듀얼 PA", color, thickness, 0, edge,
                beamsets=[beamset], pitch=settings["pitch"], element_count=settings["elements"],
                wedge_speed=settings["velocity"], part_speed=part_speed, reverse_elements=settings["reverse_elements"],
                wedge=profile, direct_only=True,
            )} if fits else {}
            comparisons[wedge_part] = (settings["velocity"], source_depth, fits, rays)
        dialog = tk.Toplevel(self.root)
        dialog.title(f"{label} · A27 송·수신 축")
        dialog.transient(self.root)
        frame = ttk.Frame(dialog, padding=12)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text=f"빔셋 {index + 1} · 굴절각 선택").pack(anchor="w")
        angle_picker = ttk.Combobox(frame, state="readonly", values=tuple(f"{angle:.8g}" for angle in angles))
        angle_picker.current(angles.index(initial))
        angle_picker.pack(anchor="w", pady=(3, 6))
        wedge_picker = ttk.Combobox(frame, state="readonly", values=tuple(comparisons), width=34)
        wedge_picker.set(hardware["wedge_part"])
        wedge_picker.pack(anchor="w", pady=(0, 6))
        plot = tk.Canvas(frame, width=500, height=300, background="#fff", highlightthickness=0)
        plot.pack()
        summary = ttk.Label(frame, wraplength=500)
        summary.pack(anchor="w", pady=(6, 0))
        columns = ("wedge", "sweep", "entry", "bottom", "crossing")
        table = ttk.Treeview(frame, columns=columns, show="headings", height=2)
        for column, header, width in zip(columns, ("웨지", "스윕 입사 X", "선택각 입사 X", "저면 X", "축 교차 깊이"),
                                         (72, 126, 102, 86, 106)):
            table.heading(column, text=header)
            table.column(column, width=width, anchor="center", stretch=False)
        table.pack(pady=(6, 0))
        ttk.Label(frame, text=f"동일 웨지 앞 X {front:+.2f} mm · 표의 거리 단위 mm\n"
                             "스윕·저면은 단면 근사, 축 교차는 공칭 간격을 배열 중심 간격으로 가정한 보조축 투영입니다. "
                             "실제 초점·빔 폭·검출 감도는 계산하지 않습니다.",
                  wraplength=500).pack(anchor="w", pady=(6, 0))

        def draw_axes(_event=None):
            plot.delete("all")
            angle = angles[angle_picker.current()]
            table.delete(*table.get_children())
            for wedge_part, (velocity, source_depth, fits, rays) in comparisons.items():
                name = "DNCR" if wedge_part == A27_DNCR_WEDGE else "FD15"
                entries = [ray[1][0] for ray in rays.values()]
                span = f"{min(entries):+.2f} ~ {max(entries):+.2f}" if entries else ("—" if fits else "장착 범위 밖")
                ray = rays.get(angle)
                entry = f"{ray[1][0]:+.2f}" if ray else "—"
                bottom = f"{ray[2][0]:+.2f}" if ray and ray.first_face == "bottom" else "—"
                axes = a27_transverse_axes(angle, -source_depth, thickness, velocity, part_speed, wedge_part) if fits else None
                crossing = f"{axes[2]:.2f}" if axes else "—"
                table.insert("", "end", values=(name, span, entry, bottom, crossing))
            selected_wedge = wedge_picker.get()
            velocity, source_depth, fits, _ = comparisons[selected_wedge]
            if not fits:
                summary.configure(text="선택한 웨지는 현재 웨지 앞 X 위치에 장착할 수 없습니다.")
                return
            result = a27_transverse_axes(angle, -source_depth, thickness, velocity, part_speed, selected_wedge)
            if result is None:
                summary.configure(text="이 각도에서는 공칭 종파 축을 계산할 수 없습니다.")
                return
            tx, rx, crossing = result
            limit = max(abs(x) for x, _ in (*tx, *rx)) + 4
            factor = min(220 / limit, 220 / (thickness - source_depth))

            def coords(path):
                return [pixel for x, depth in path for pixel in (250 + x * factor, 42 + (depth - source_depth) * factor)]

            _, top, _, bottom = coords(((0, 0), (0, thickness)))
            plot.create_rectangle(25, top, 475, bottom, fill="#eef4fa", outline="#94a3b8")
            plot.create_line(250, 30, 250, bottom, fill="#94a3b8", dash=(3, 3))
            for path, color, text in ((tx, "#a1258b", "Tx"), (rx, "#087f8c", "Rx")):
                plot.create_line(*coords(path), fill=color, width=2, arrow="last")
                x, y = coords(path[:1])
                plot.create_text(x, y - 12, text=text, fill=color)
            if 0 <= crossing <= thickness:
                x, y = coords(((0, crossing),))
                plot.create_oval(x - 4, y - 4, x + 4, y + 4, fill="#ffe270", outline="#674500")
            location = "판 내부" if 0 <= crossing <= thickness else "판 밖"
            summary.configure(text=f"{angle:g}° 종파 · 공칭 축 교차 깊이 {crossing:.2f} mm ({location}) · 판 두께 {thickness:g} mm")

        angle_picker.bind("<<ComboboxSelected>>", draw_axes)
        wedge_picker.bind("<<ComboboxSelected>>", draw_axes)
        ttk.Button(frame, text="닫기", command=dialog.destroy).pack(anchor="e", pady=(8, 0))
        draw_axes()

    def export_focus_law_preview(self, probe_id):
        if any(id(probe[-2]) == probe_id and probe[-2]["transducer_part"] == A27_DMA_PROBE for probe in self.probes):
            messagebox.showinfo("집속 지연 CSV", "A27 DMA의 송·수신 배열 지연 산출은 지원하지 않습니다.", parent=self.root)
            return
        self.draw()
        rows = self.focus_law_previews.get(probe_id)
        if not rows:
            messagebox.showinfo("집속 지연 CSV", "집속 지연을 산출할 수 있는 확인 빔을 먼저 선택하세요.",
                                parent=self.root)
            return
        filename = filedialog.asksaveasfilename(
            parent=self.root, title="검토용 집속 지연 저장", initialfile="focus-delay-review.csv",
            defaultextension=".csv", filetypes=(("CSV", "*.csv"),),
        )
        if not filename:
            return
        try:
            with open(filename, "w", encoding="utf-8-sig", newline="") as stream:
                writer = csv.writer(stream)
                writer.writerow(("beamset", "angle_deg", "element", "source_x_mm", "source_y_mm",
                                 "entry_x_mm", "entry_y_mm", "focus_x_mm", "focus_y_mm", "tx_delay_us"))
                writer.writerows(rows)
        except OSError as error:
            messagebox.showerror("집속 지연 저장", str(error), parent=self.root)

    def add_angle_check(self, card, hardware, beamsets):
        probe_id = id(hardware)
        panel = ttk.Frame(card)
        panel.pack(fill="x", pady=(4, 0))
        row = ttk.Frame(panel)
        row.pack(fill="x")
        ttk.Label(row, text="확인 각도 (°)").pack(side="left")
        angle_text = tk.StringVar(value="")
        entry = ttk.Entry(row, textvariable=angle_text, width=6)
        entry.pack(side="left", padx=4)
        picker = ttk.Combobox(panel, state="readonly")
        slider = ttk.Scale(panel, from_=0, to=1)
        slider.pack(fill="x")
        readout = ttk.Label(panel, wraplength=240, justify="left")
        self.angle_readouts[probe_id] = readout
        ttk.Button(panel, text="집속 지연 CSV…",
                   command=lambda: self.export_focus_law_preview(probe_id)).pack(anchor="w", pady=(3, 0))

        def angles():
            index = picker.current()
            return beamsets[index].angles() if 0 <= index < len(beamsets) else []

        def choose(value):
            options = angles()
            if not options:
                return
            index = min(len(options) - 1, max(0, round(float(value))))
            angle = options[index]
            selection = (picker.current(), angle)
            angle_text.set(f"{angle:g}")
            if self.angle_checks.get(probe_id) != selection:
                self.angle_checks.pop(probe_id, None)
                self.angle_checks[probe_id] = selection
                self.draw()

        def reset():
            self.angle_checks.pop(probe_id, None)
            angle_text.set("")
            readout.pack_forget()
            self.draw()

        def configure_slider():
            options = angles()
            selection = self.angle_checks.get(probe_id)
            slider.configure(command="", to=max(1, len(options) - 1))
            slider.state(["!disabled"] if len(options) > 1 else ["disabled"])
            if options:
                value = selection[1] if selection else options[len(options) // 2]
                slider.set(min(range(len(options)), key=lambda i: abs(options[i] - value)))
            slider.configure(command=choose)

        def refresh():
            selection = self.angle_checks.get(probe_id)
            previous_index = picker.current()
            picker.configure(values=tuple(f"빔셋 {i + 1}" for i in range(len(beamsets))))
            if beamsets:
                desired_index = selection[0] if selection else previous_index
                picker.current(min(max(0, desired_index), len(beamsets) - 1))
            else:
                picker.set("")
            if len(beamsets) > 1:
                picker.pack(fill="x", before=slider)
            else:
                picker.pack_forget()
            if selection and (selection[0] != picker.current() or selection[1] not in angles()):
                self.angle_checks.pop(probe_id, None)
                angle_text.set("")
                readout.pack_forget()
            elif selection:
                angle_text.set(f"{selection[1]:g}")
            entry.configure(state="normal" if beamsets else "disabled")
            configure_slider()

        def select_set(_event):
            reset()
            configure_slider()

        def enter_angle(_event):
            options = angles()
            if not options:
                return
            try:
                value = float(angle_text.get())
                if not isfinite(value):
                    raise ValueError
            except ValueError:
                selected = self.angle_checks.get(probe_id)
                angle_text.set(f"{selected[1]:g}" if selected else "")
                return
            index = min(range(len(options)), key=lambda i: abs(options[i] - value))
            slider.configure(command="")
            slider.set(index)
            slider.configure(command=choose)
            choose(index)

        ttk.Button(row, text="전체", command=reset).pack(side="right")
        entry.bind("<Return>", enter_angle)
        picker.bind("<<ComboboxSelected>>", select_set)
        refresh()
        return refresh

    def select_ut_entry_distance(self, hardware):
        self.tabs.select(self.canvas)
        self.selected_ut = id(hardware)
        self.draw()
        if self.canvas.find_withtag("selected_ut_entry"):
            self.drawing_status.configure(text="용접부 중심 → 입사점 수평 거리")
        else:
            self.drawing_status.configure(text="입사점 거리는 용접부 중심이 있는 단면에서 상면 탐촉자를 표시할 때 계산합니다.")

    def configure_probe(self, name, hardware, refresh_beamsets=None):
        single = any(probe[4] == "일반 UT" and probe[-2] is hardware for probe in self.probes)
        dialog = tk.Toplevel(self.root)
        dialog.title(f"{name} · 탐촉자 설정")
        dialog.transient(self.root)
        form = ttk.Frame(dialog, padding=12)
        form.pack(fill="both", expand=True)
        fields = {}
        if hardware["transducer_part"] == A27_DMA_PROBE and hardware["wedge_part"] in A27_TRANSVERSE_GEOMETRY:
            roof, separation = A27_TRANSVERSE_GEOMETRY[hardware["wedge_part"]]
            ttk.Label(form, text=f"Tx/Rx 각 16×2 · 보조축 피치 3.00 mm · Roof {roof:.2f}° · Separation {separation:.2f} mm"
                                 "\n종파 단면 근사 · 송수신 축은 카드의 미리보기에서 확인",
                      wraplength=525).pack(anchor="w", pady=(0, 6))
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
        model_info = ttk.LabelFrame(preset_row, text="웨지 모델 정보", padding=6)
        model_info.pack(fill="x", pady=(6, 0))
        model_summary = ttk.Label(model_info, wraplength=525)
        model_summary.pack(anchor="w")
        model_source = ttk.Button(model_info)
        model_source.pack(anchor="w", pady=(4, 0))
        for name, (probe, wedge) in PROBE_WEDGE_PRESETS.items():
            if (hardware["transducer_part"], hardware["wedge_part"]) == (probe, wedge):
                preset_picker.set(name)
                break
        sections = (
            ("변환자", (("transducer_part", "품번"), ("manufacturer", "제조사"),
                      ("serial_number", "시리얼 번호"), ("frequency", "주파수 (MHz)"),
                      ("elements", "소자 수"), ("pitch", "소자 피치 (mm)"),
                      ("element_width", "소자 폭 (mm)"), ("passive_width", "패시브 폭 (mm)"),
                      ("instrument", "장비 ID"), ("channel", "시작 채널"))),
            ("웨지", (("wedge_part", "품번"), ("velocity", "음속 (mm/µs)"),
                   ("wedge_length", "길이 (mm)"), ("wedge_height", "높이 (mm)"),
                   ("wedge_width", "폭 (mm)"), ("angle", "탐촉자 장착면 각도 (°)"),
                   ("wedge_x", "X · 앞면 기준 (mm)"), ("wedge_xt", "Xt · 뒷면 기준 (mm)"),
                   ("wedge_z", "Z · 첫 소자 높이 (mm)"))),
        )
        coordinate_mode = tk.BooleanVar(value=hardware["use_element_origin"])
        wave_options = {"미확인": "", "횡파": "shear", "종파": "longitudinal"}
        wave_names = {value: label for label, value in wave_options.items()}
        wave_picker = None
        coordinate_fields = {}
        wedge_input_widgets = {}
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
                    if single and key == "elements":
                        entry.configure(state="readonly")
                    if key in ("wedge_length", "wedge_x", "wedge_xt", "wedge_z"):
                        coordinate_fields[key] = entry
                    if key in ("velocity", "angle"):
                        wedge_input_widgets[key] = entry
                fields[key] = value
            if title == "변환자":
                ttk.Button(section, text="목록에서 가져오기…",
                           command=lambda: self.import_transducer(dialog, fields, refresh_choices)).grid(
                               row=len(rows), columnspan=2, sticky="e", pady=(6, 0))
            else:
                ttk.Checkbutton(section, text="첫 소자 기준 X·Xt·Z 사용", variable=coordinate_mode).grid(
                    row=len(rows), columnspan=2, sticky="w", pady=(6, 0))
                ttk.Label(section, text="시험체 내 파형").grid(row=len(rows) + 1, column=0, sticky="w")
                wave_picker = ttk.Combobox(section, state="readonly", values=tuple(wave_options), width=15)
                wave_picker.grid(row=len(rows) + 1, column=1, sticky="ew")

        def refresh_wave(*_args):
            wedge, probe = fields["wedge_part"].get(), fields["transducer_part"].get()
            known = known_wedge_wave(wedge, probe)
            unchanged = (wedge, probe) == (hardware["wedge_part"], hardware["transducer_part"])
            wave_picker.set(wave_names[known or (hardware.get("wedge_wave", "") if unchanged else "")])
            wave_picker.configure(state="disabled" if known else "readonly")
            model = wedge.strip().upper()
            if model not in WEDGE_DIMENSIONS:
                model_info.pack_forget()
                return
            if not model_info.winfo_manager():
                model_info.pack(fill="x", pady=(6, 0))
            # The wedge model encodes nominal refraction in steel.
            nominal = re.fullmatch(r"(SA\d+)-(?:N(\d+)|(0))([SL])", model)
            if nominal:
                family, oblique_angle, straight_angle, wave = nominal.groups()
                angle = oblique_angle or straight_angle
                wave_label = "종파" if wave == "L" else "횡파"
                model_summary.configure(text=f"{model} · {family[1:]} 계열용 · {wave_label} {angle}° (강재 공칭 굴절각)\n"
                                             "이 품번으로 확인된 사진 없음")
            source = WEDGE_SPEC_URLS.get(model, WEDGE_CATALOG_URL)
            model_source.configure(text="Evident 공식 제품 사양" if model in WEDGE_SPEC_URLS else "Evident 웨지 사양표",
                                   command=lambda: webbrowser.open(source))

        for key in ("wedge_part", "transducer_part"):
            fields[key].trace_add("write", refresh_wave)
        refresh_wave()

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

        last_preset = (hardware["transducer_part"], hardware["wedge_part"])

        def choose_wedge(wedge):
            nonlocal last_preset
            selection = (fields["transducer_part"].get(), wedge)
            if selection == last_preset:
                return
            last_preset = selection
            length, height, width = WEDGE_DIMENSIONS[wedge]
            coordinate_mode.set(False)
            values = {"wedge_part": wedge, "wedge_width": width,
                      "wedge_length": length, "wedge_height": height}
            catalog_geometry = {
                ("5L64-A2", "SA2-N60L"): SA2_N60L_5L64,
                ("5L32-A31", "SA31-N55S-IHC"): SA31_N55S_IHC,
            }.get(selection)
            if catalog_geometry:
                values.update(catalog_geometry)
            elif wedge == "SA2-N60L":
                values.update(angle="", velocity="")
            elif wedge.startswith("SA31-"):
                values.update(angle=0.0 if wedge == "SA31-0L" else "", velocity="")
            for key, value in values.items():
                fields[key].set(str(value))
            if catalog_geometry:
                coordinate_mode.set(True)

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
            for key, label, required, valid, bounds in (
                ("velocity", "웨지 음속", "웨지 음속을 입력하세요.", lambda value: 0 < value <= 20, "0 초과~20 mm/µs"),
                ("angle", "탐촉자 장착면 각도", "탐촉자 장착면 각도를 입력하세요.",
                 lambda value: 0 <= value < 90, "0° 이상~90° 미만"),
            ):
                value = fields[key].get().strip()
                try:
                    if not valid(float(value)):
                        raise ValueError
                except ValueError:
                    message = required if not value else f"{label}의 입력 범위는 {bounds}입니다."
                    messagebox.showerror("웨지 입력 확인", message, parent=dialog)
                    wedge_input_widgets[key].focus_set()
                    return
            try:
                values = {key: (hardware[key] if not coordinate_mode.get() and key in ("wedge_x", "wedge_xt", "wedge_z")
                                else type(hardware[key])(field.get().strip())) for key, field in fields.items()}
                values["use_element_origin"] = coordinate_mode.get()
                values["wedge_wave"] = wave_options[wave_picker.get()]
                if not (1 <= values["elements"] <= 4096 and 1 <= values["instrument"] <= 4096
                        and 1 <= values["channel"] <= 65536 and 0 < values["frequency"] <= 100
                        and 0 < values["element_width"] <= values["pitch"] <= 100
                        and 0 < values["passive_width"] <= 1000 and 0 < values["wedge_width"] <= 1000
                        and 5 <= values["wedge_length"] <= 1000 and 1 <= values["wedge_height"] <= 500):
                    raise ValueError
            except ValueError:
                messagebox.showerror("입력 확인", "수치 범위를 확인하세요. 소자 폭은 피치 이하여야 합니다.", parent=dialog)
                return
            if single:
                values.update(elements=1, reverse_elements=False)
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

        ttk.Label(form, text="웨지 음속과 장착면 각도는 실제 장비의 웨지 설정에서 확인하세요. 품번의 60°는 강재 내 공칭 굴절각입니다.",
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
        offset, _, color, direction, kind, label, *_ = next(probe for probe in self.probes if probe[-1] is beamsets)
        single = kind == "일반 UT"
        active_color = beamset_color(index, color)
        self.editing_beamset = (beamsets, index)
        dialog = tk.Toplevel(self.root)
        dialog.title(f"{label} · 굴절각" if single else f"{label} · 빔셋 {index + 1}")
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
            entry = ttk.Entry(form, width=9)
            entry.insert(0, str(value))
            if not single or row in (0, 5):
                ttk.Label(form, text="굴절각 (°)" if single and row == 0 else label).grid(
                    row=row, column=0, sticky="w", padx=(0, 8), pady=3)
                entry.grid(row=row, column=1)
            fields.append(entry)
        summary = ttk.Label(form)
        summary.grid(row=6, columnspan=2, sticky="w", pady=(8, 0))
        position_label = ttk.Label(form, foreground=active_color)
        position_label.grid(row=7, columnspan=2, sticky="w")
        automatic = tk.BooleanVar(value=current.use_refraction)
        skip = tk.StringVar(value=f"{current.ut_skip:g}")
        preview = tk.Canvas(form, width=340, height=46, background="#f1f5f9", highlightthickness=0)
        if not single:
            preview.grid(row=8, columnspan=2, sticky="ew", pady=(4, 0))

        count_mode = tk.BooleanVar(value=not single and current.beam_count is not None)
        count_value = tk.StringVar(value=str(current.beam_count or len(current.angles())))
        count_box = ttk.Checkbutton(form, text="빔 개수 직접 지정", variable=count_mode,
                                   command=lambda: change_mode())
        count_entry = ttk.Entry(form, textvariable=count_value, width=9)
        count_entry.bind("<KeyRelease>", lambda event: redraw(event))
        zone = tk.StringVar(value=current.zone_name)
        pa_display_skip = tk.StringVar(value=f"{current.pa_display_skip:g}")
        crop_modes = {"스킵": "skip", "음로 거리 (mm)": "distance", "음로 시간 (µs)": "time"}
        crop_mode = tk.StringVar(value=next(label for label, key in crop_modes.items() if key == current.pa_crop_mode))
        crop_limit = tk.StringVar(value=f"{current.pa_crop_limit:g}")
        highlight = tk.StringVar(value="")
        recorded_fields = {
            key: tk.StringVar(value=f"{getattr(current, key):g}")
            for key in ("focus_length", "gate_start", "gate_length", "gate2_length")
        }
        spread_drop = tk.StringVar(value=f"{current.spread_drop_db:g}")
        focus_modes = {"빔 음로 (Half Path)": "half_path", "수직 깊이 (True Depth)": "true_depth",
                       "펼친 깊이 (저면 반사 포함)": "unfolded_depth", "저면 반사 후 실제 깊이": "reflected_depth"}
        focus_mode = tk.StringVar(value=next(label for label, key in focus_modes.items() if key == current.focus_mode))
        acoustic_summary = ttk.Label(form, wraplength=330)

        def read_values():
            start, stop = (float(field.get()) for field in fields[:2])
            step = current.step if count_mode.get() else float(fields[2].get())
            first, aperture = (int(field.get()) for field in fields[3:5])
            beam_count = int(count_value.get()) if count_mode.get() else None
            if beam_count is not None and not (1 <= beam_count <= 801 and (beam_count == 1 or start < stop)):
                raise ValueError
            if single:
                stop, step, first, aperture = start, 1.0, 1, 1
            entry_offset = float(fields[5].get())
            if not (0 <= start <= stop <= 80 and 0.1 <= step <= 80
                    and first >= 1 and aperture >= 1 and first + aperture - 1 <= count
                    and -22 <= entry_offset <= 0):
                raise ValueError
            recorded = {key: float(value.get()) for key, value in recorded_fields.items()}
            if len(zone.get().strip()) > 120 or any(not 0 <= value <= 1000000 for value in recorded.values()):
                raise ValueError
            limit = current.pa_crop_limit if crop_modes[crop_mode.get()] == "skip" else float(crop_limit.get())
            drop_db = float(spread_drop.get())
            if not (0 < limit <= 1000000 and -60 <= drop_db <= -0.1):
                raise ValueError
            return Beamset(start, stop, step, first, aperture, entry_offset, automatic.get(), order_choices[order.get()],
                           float(skip.get()) if single else current.ut_skip, beam_count, zone.get().strip(),
                           pa_display_skip=float(pa_display_skip.get()), pa_crop_mode=crop_modes[crop_mode.get()],
                           pa_crop_limit=limit, spread_drop_db=drop_db, focus_mode=focus_modes[focus_mode.get()],
                           **recorded)

        def beam_estimate_text(beamset, active):
            speed = self.beam_speed(hardware)
            wedge_angle = wedge_profile(hardware).angle
            projected = [pa_refracted_aperture(active, wedge_angle, angle, hardware["velocity"], speed)
                         for angle in beamset.angles()]
            estimates = [pa_unfocused_estimate(width, hardware["passive_width"], hardware["frequency"],
                                               speed, beamset.spread_drop_db)
                         for width in projected if width is not None]
            if not estimates:
                return "비집속 근사 · 굴절 유효 개구 산출 불가"
            near = [length for length, _ in estimates]
            spread = [angle for _, angle in estimates if angle is not None]
            if spread:
                spread_text = f"{min(spread):.2f}~{max(spread):.2f}°"
                if len(spread) < len(estimates):
                    spread_text += " (일부 90° 이내 미도달)"
            else:
                spread_text = "90° 이내 미도달"
            return (f"근거리장 {min(near):.2f}~{max(near):.2f} mm · 확산 반각 {spread_text}\n"
                    "평면 계면·비집속 유효 개구 근사 (웨지 내 전파거리 미반영)")

        def redraw(_event=None):
            preview.delete("all")
            try:
                beamset = read_values()
            except ValueError:
                summary.configure(text=f"각도와 소자 범위를 확인하세요. 전체 소자 {count}개")
                acoustic_summary.configure(text="")
                return
            beamsets[index:index + 1] = [beamset]
            self.draw()
            reversed_order = element_order(beamset, hardware["reverse_elements"])
            first, aperture = beamset.first_element, beamset.aperture
            last = first + aperture - 1
            used = (aperture - 1) * hardware["pitch"] + hardware["element_width"]
            if not single:
                acoustic_summary.configure(text=beam_estimate_text(beamset, used))
            angles = beamset.angles()
            interval = f" · 간격 {beamset.angle_interval():.4g}°" if count_mode.get() and len(angles) > 1 else ""
            summary.configure(text=f"빔 {len(angles)}개{interval} · 사용 개구 {used:.2f} mm")
            incline = self.piece_incline()
            left_incline = self.piece_left_incline()
            matching_wave = self.probe_wave_matches(hardware)
            rays = list(probe_rays(offset.get(), direction, kind, color, self.thickness.get(), incline,
                                   self.piece_length.get() / 2, beamsets=[beamset], pitch=hardware["pitch"],
                                   element_count=count, wedge_speed=hardware["velocity"], part_speed=self.beam_speed(hardware),
                                   reverse_elements=reversed_order, wedge=wedge_profile(hardware), caps=self.ray_caps(),
                                   outline=self.filled_butt_outline() or self.piece_outline, left_incline=left_incline,
                                   direct_only=self.direct_only)) if matching_wave else []
            entry_x = [path[1][0] for _, path in rays]
            if not single and beamset.focus_length > 0:
                flat_top = not self.piece_outline and not incline and not left_incline
                velocity = self.beam_speed(hardware)
                visible_foci = 0
                weld_foci = 0
                _, groove_angle, root, gap, _, _ = self.weld
                for _, path in rays:
                    focus_distance = pa_focus_distance(path, beamset, flat_top)
                    if focus_distance is not None:
                        displayed = pa_display_path(path, beamset, velocity)
                        focus = pa_sound_path_interval(displayed, focus_distance, focus_distance)
                        if focus:
                            visible_foci += 1
                            if flat_top:
                                x, y = focus[0]
                                depth = y - path[1][1]
                                half_width = gap / 2 + max(0, self.thickness.get() - root - depth) * tan(radians(groove_angle))
                                weld_foci += abs(x) <= half_width and 0 <= depth <= self.thickness.get()
                status = f"초점 표시 {visible_foci}/{len(angles)}개 빔"
                if flat_top:
                    status += f" · 용접부 내부 {weld_foci}개 (공칭)"
                if beamset.focus_mode == "true_depth":
                    if not flat_top:
                        status += " · 평판 직사 구간에서 지원"
                    elif rays:
                        max_depth = max(path[2][1] - path[1][1] for _, path in rays)
                        status += f" · 첫 경계 최대 깊이 {max_depth:.2f} mm"
                        if beamset.focus_length >= max_depth:
                            status += " · 목표 깊이 미도달"
                elif beamset.focus_mode in ("unfolded_depth", "reflected_depth") and not visible_foci:
                    status += " · 평판, 목표 깊이 및 1스킵 표시 확인"
                summary.configure(text=summary.cget("text") + "\n" + status)
            if entry_x:
                position_label.configure(text=f"■ 입사 X {min(entry_x):.2f} ~ {max(entry_x):.2f} mm")
            elif matching_wave:
                position_label.configure(text="■ 웨지 접촉면을 통과하는 빔 없음")
            else:
                position_label.configure(text="■ 시험체 파형과 일치하는 웨지를 지정하세요.")
            if automatic.get() and matching_wave:
                slope = -incline if offset.get() > 0 else left_incline
                incident_angles = [vectors[2] for angle in beamset.angles()
                                   if (vectors := interface_vectors(angle, direction, slope, hardware["velocity"], self.beam_speed(hardware)))]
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
            show_preview_element(event)

        preview_hint = "소자를 클릭하거나 파란 구간을 끌어 이동"
        preview_status = ttk.Label(form, text=preview_hint)

        def show_preview_element(event):
            text = preview_hint
            if 10 <= event.x <= 330 and 5 <= event.y <= 27:
                element = element_at(event.x)
                text = f"{element}번 소자"
                try:
                    first, aperture = (int(field.get()) for field in fields[3:5])
                except ValueError:
                    pass
                else:
                    if first <= element < first + aperture:
                        text += " · 사용 중"
            preview_status.configure(text=text)

        preview.configure(cursor="hand2")
        preview.bind("<Button-1>", press_preview)
        preview.bind("<B1-Motion>", drag_preview)
        preview.bind("<Motion>", show_preview_element)
        preview.bind("<Leave>", lambda _event: preview_status.configure(text=preview_hint))
        if not single:
            preview_status.grid(row=9, columnspan=2, sticky="w")
        def change_mode():
            fields[5].configure(state="disabled" if automatic.get() else "normal")
            if not single:
                fields[2].configure(state="disabled" if count_mode.get() else "normal")
                count_entry.configure(state="normal" if count_mode.get() else "disabled")
            redraw()

        ttk.Checkbutton(form, text="음속으로 입사각·입사점 계산", variable=automatic, command=change_mode).grid(
            row=10, columnspan=2, sticky="w")
        order_picker = ttk.Combobox(form, textvariable=order, values=tuple(order_choices), state="readonly", width=17)
        if single and self.direct_only:
            ttk.Label(form, text="표시 범위 · 직사빔").grid(row=11, columnspan=2, sticky="w", pady=(5, 0))
        elif single:
            ttk.Label(form, text="빔 표시 범위 (스킵)").grid(row=11, column=0, sticky="w", pady=(5, 0))
            skip_picker = ttk.Combobox(form, textvariable=skip, values=("0.5", "1", "1.25"), state="readonly", width=8)
            skip_picker.grid(row=11, column=1, sticky="e", pady=(5, 0))
            skip_picker.bind("<<ComboboxSelected>>", redraw)
        else:
            ttk.Label(form, text="이 빔셋의 소자 순서").grid(row=11, column=0, sticky="w", pady=(5, 0))
            order_picker.grid(row=11, column=1, sticky="e", pady=(5, 0))
        order_picker.bind("<<ComboboxSelected>>", redraw)
        if not single:
            count_box.grid(row=12, column=0, sticky="w", pady=(5, 0))
            count_entry.grid(row=12, column=1, sticky="e", pady=(5, 0))
            ttk.Label(form, text="구역명").grid(row=13, column=0, sticky="w")
            ttk.Entry(form, textvariable=zone, width=16).grid(row=13, column=1, sticky="e")
            records = ttk.LabelFrame(form, text="초점·게이트 · 확인 빔 단면 표시", padding=6)
            records.grid(row=14, columnspan=2, sticky="ew", pady=(5, 0))
            ttk.Label(records, text="초점 기준").grid(row=0, column=0, sticky="w")
            focus_picker = ttk.Combobox(records, textvariable=focus_mode, values=tuple(focus_modes),
                                        state="readonly", width=20)
            focus_picker.grid(row=0, column=1, sticky="e")
            focus_picker.bind("<<ComboboxSelected>>", redraw)
            for row, (key, title) in enumerate(zip(recorded_fields, (
                    "초점값 (mm)", "게이트 시작 (mm)", "게이트 길이 (mm)", "게이트 2 길이 (게이트 1 직후, mm)")), start=1):
                ttk.Label(records, text=title).grid(row=row, column=0, sticky="w")
                record_entry = ttk.Entry(records, textvariable=recorded_fields[key], width=9)
                record_entry.grid(row=row, column=1, padx=6)
                record_entry.bind("<KeyRelease>", redraw)
            if kind in ("PA", "듀얼 PA"):
                ttk.Label(form, text="강조할 빔 번호 (선택)").grid(row=15, column=0, sticky="w")
                ttk.Entry(form, textvariable=highlight, width=9).grid(row=15, column=1, sticky="e")
                mode_picker = ttk.Combobox(form, textvariable=crop_mode, values=tuple(crop_modes),
                                           state="readonly", width=16)
                mode_picker.grid(row=16, column=0, sticky="w")
                display_picker = ttk.Combobox(form, textvariable=pa_display_skip, values=("0.5", "1"),
                                              state="readonly", width=8)
                limit_entry = ttk.Entry(form, textvariable=crop_limit, width=9)
                display_picker.bind("<<ComboboxSelected>>", redraw)
                limit_entry.bind("<KeyRelease>", redraw)

                def change_crop(_event=None):
                    if crop_modes[crop_mode.get()] == "skip":
                        limit_entry.grid_remove()
                        display_picker.grid(row=16, column=1, sticky="e")
                    else:
                        display_picker.grid_remove()
                        limit_entry.grid(row=16, column=1, sticky="e")
                    redraw()

                mode_picker.bind("<<ComboboxSelected>>", change_crop)
                change_crop()
                ttk.Label(form, text="진폭 저하 기준 (dB)").grid(row=17, column=0, sticky="w")
                drop_entry = ttk.Entry(form, textvariable=spread_drop, width=9)
                drop_entry.grid(row=17, column=1, sticky="e")
                drop_entry.bind("<KeyRelease>", redraw)
                acoustic_summary.grid(row=18, columnspan=2, sticky="w")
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
                messagebox.showerror("입력 확인", f"각도 0~80°, 간격 0.1~80° 또는 빔 개수 1~801개, 소자 1~{count}번, 입사 위치 오프셋 -22~0 mm 범위로 입력하세요. 빔을 여러 개 지정할 때는 종료각이 시작각보다 커야 합니다. 구역명은 120자까지, 초점·게이트 기록값은 0~1,000,000 mm 범위입니다.", parent=dialog)
                return
            if highlight.get().strip():
                angles = beamset.angles()
                try:
                    beam_number = int(highlight.get())
                    if not 1 <= beam_number <= len(angles):
                        raise ValueError
                except ValueError:
                    messagebox.showerror("빔 번호", f"1~{len(angles)} 사이의 빔 번호를 입력하세요.", parent=dialog)
                    return
                probe_id = id(hardware)
                self.angle_checks.pop(probe_id, None)
                self.angle_checks[probe_id] = (index, angles[beam_number - 1])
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

        ttk.Button(form, text="적용", command=apply).grid(row=19, column=1, pady=(8, 0))
        if existing and not single:
            ttk.Button(form, text="삭제", command=remove).grid(row=19, column=0, pady=(8, 0))
        ttk.Button(form, text="취소", command=cancel).grid(row=20, column=1, pady=(4, 0))
        dialog.bind("<Return>", lambda _event: apply())
        dialog.bind("<Escape>", lambda _event: cancel())
        dialog.protocol("WM_DELETE_WINDOW", cancel)
        dialog.grab_set()

    def place_t_probes(self, side=None):
        if self.piece_shape.get() != T_SHAPE:
            messagebox.showinfo("T형 탐촉자 배치", "시험체 설정에서 T형을 적용하세요.", parent=self.root)
            return
        _, member, _ = self.current_t_section()
        placements = []
        source_id = "t-section-upright"
        for inward, edge_x in ((1, min(x for x, _ in member)), (-1, max(x for x, _ in member))):
            if side is not None and inward != side:
                continue
            candidates = [probe for probe in self.probes if probe[3] == inward and probe[4] == "PA"]
            mounted = next((probe for probe in candidates if (mount := probe[-2].get("side_mount"))
                            and mount.source_id == source_id and mount.inward == inward), None)
            probe = mounted or next((probe for probe in candidates if not probe[-2].get("side_mount")), None)
            length = probe[-2]["wedge_length"] if probe else DEFAULT_PA_WEDGE_LENGTH
            depths = [y for x, y in member if x == edge_x]
            top, bottom = min(depths), max(depths)
            if bottom - top < length:
                face_name = "왼쪽" if inward > 0 else "오른쪽"
                messagebox.showinfo("T형 탐촉자 배치",
                                    f"{face_name} 수직면 {bottom - top:g} mm에 웨지 {length:g} mm를 놓을 수 없습니다.",
                                    parent=self.root)
                return
            depth = (top + length + bottom) / 2
            existing = probe[-2].get("side_mount") if probe else None
            if existing:
                depth = max(top + length, min(bottom, existing.depth))
            try:
                mount = SideMount.attach(member, edge_x, depth, inward, inward, top, bottom, source_id)
            except ValueError as error:
                messagebox.showerror("T형 탐촉자 배치", str(error), parent=self.root)
                return
            placements.append((probe, mount))
        for probe, mount in placements:
            if probe is None:
                probe = self.add_probe("PA", -40 * mount.inward)
            hardware = probe[-2]
            hardware["side_mount"] = mount
            hardware["show_wedge"] = True
            probe[1].set(True)
            self.mount_controls[id(hardware)]()
        self.side_placement = None
        self.show_probes.set(True)
        self.tabs.select(self.canvas)
        self.fit_view()
        face_name = {1: "좌측", -1: "우측", None: "좌우"}[side]
        self.drawing_status.configure(text=f"T형 수직판 {face_name} PA 배치 완료 · 웨지 앞 Y로 높이를 조정하세요.")

    def start_side_probe(self, probe):
        if self.piece_shape.get() == PIPE_SHAPE:
            self.drawing_status.configure(text="파이프는 외면 배치를 사용합니다.")
            return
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
            if source_id != "t-section-upright" and max(ys) - min(ys) <= max(xs) - min(xs):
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
    def probe_display_label(kind, label, hardware, beamsets):
        if kind != "일반 UT" or not beamsets:
            return label
        part = hardware["transducer_part"]
        family = "MWB" if part in MWB_PRESETS.values() else part or "UT"
        suffix = label.removeprefix("일반 UT ")
        return f"{family} {beamsets[0].start:g}° #{suffix}" if suffix.isdigit() else f"{family} {beamsets[0].start:g}° · {label}"

    @staticmethod
    def draw_probe_mount(canvas, points, local, wedge, hardware, label, tags=(), *, conventional=False, entry_u=None):
        if conventional:
            body = wedge.compact_housing(entry_u)
            height = -body[-1][1]
            canvas.create_polygon(*points(*(local(*point) for point in body)), fill="#a6adb8",
                                  outline="#343454", tags=(*tags, "transducer_body"))
            canvas.create_line(*points(*(local(*point) for point in wedge.housing_sole_line(entry_u))),
                               fill="#343454", tags=(*tags, "transducer_body"))
            canvas.create_text(*points(local((body[0][0] + body[1][0]) / 2, -height - 5)), text=label,
                               fill="#18283c", tags=(*tags, "probe_label"))
            return
        body = wedge.transducer_outline(hardware["pitch"], hardware["elements"])
        canvas.create_polygon(*points(*(local(*point) for point in body)),
                              fill="#645fa8", outline="#343454", tags=(*tags, "transducer_body"))
        model_tags = (*tags, "hardware_model_label")
        transducer_part = hardware["transducer_part"].strip()
        a27 = transducer_part == A27_DMA_PROBE
        if a27:
            transducer_part = "A27"
        if transducer_part:
            x0, y0, x1, y1 = points(local(*body[1]), local(*body[2]))
            contact_x, contact_y = points(local(*body[0]))
            normal_x, normal_y = x0 - contact_x, y0 - contact_y
            normal_length = hypot(normal_x, normal_y)
            angle = (degrees(atan2(y0 - y1, x1 - x0)) + 90) % 180 - 90
            if normal_length:
                canvas.create_text((x0 + x1) / 2 + 8 * normal_x / normal_length,
                                   (y0 + y1) / 2 + 8 * normal_y / normal_length,
                                   text=transducer_part, angle=angle, font=("TkDefaultFont", 8),
                                   fill="#18283c", tags=model_tags)
        wedge_part = hardware["wedge_part"].strip()
        if a27:
            wedge_part = {A27_DNCR_WEDGE: "DNCR", A27_FD15_WEDGE: "FD15"}.get(wedge_part, wedge_part)
        if wedge_part:
            x0, y0, x1, y1 = points(local(WEDGE_FRONT - 2, 0),
                                    local(WEDGE_FRONT - 2, -wedge.height))
            angle = (degrees(atan2(y0 - y1, x1 - x0)) + 90) % 180 - 90
            canvas.create_text((x0 + x1) / 2, (y0 + y1) / 2, text=wedge_part,
                               angle=angle, font=("TkDefaultFont", 8), fill="#18283c", tags=model_tags)
        if hardware["transducer_part"] == "5L64-A2" and hardware["wedge_part"].startswith("SA2-N55S"):
            reversed_mount = hardware["reverse_elements"]
            inner, outer = (body[3], body[2]) if reversed_mount else (body[0], body[1])
            dx, dy = outer[0] - inner[0], outer[1] - inner[1]
            cable_end = (outer[0] + 2.5 * dx, outer[1] + 2.5 * dy)
            canvas.create_line(*points(local(*outer), local(*cable_end)), fill="#334155", width=3,
                               capstyle="round", tags=(*tags, "probe_cable"))
            label += " · 역방향 (4·2번 홀)" if reversed_mount else " · 정방향 (1·3번 홀)"
        if not a27:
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
            show_index = kind != "일반 UT" and self.show_probe_index.get()
            if mount.source_id == "t-section-upright" and self.piece_shape.get() == T_SHAPE:
                plate, upright, weld = self.current_t_section()
                joint_level = 0
                if kind != "TOFD":
                    joint = (upright, weld, plate), self.thickness.get()
            elif show_index or (self.show_auto_reinforcement.get() and kind != "TOFD"):
                for plate in faces:
                    if (weld := t_joint_caps([member, plate], *self.reinforcement_sizes, fill_boundary=True)):
                        joint_level = min(depth for _, depth in plate)
                        if self.show_auto_reinforcement.get() and kind != "TOFD":
                            joint = (member, weld, plate), max(depth for _, depth in plate)
                        break

            def local(u, v):
                return mount.point(position + direction * u, v)

            conventional = kind == "일반 UT"
            rays = []
            if hardware["show_wedge"]:
                if (enabled.get() or conventional) and self.probe_wave_matches(hardware):
                    rays = list(probe_rays(position, direction, kind, color, self.thickness.get(), 0,
                                           self.piece_length.get() / 2, beamsets=beamsets, pitch=hardware["pitch"],
                                           element_count=hardware["elements"], wedge_speed=hardware["velocity"],
                                           part_speed=self.beam_speed(hardware), reverse_elements=hardware["reverse_elements"],
                                           wedge=wedge, outline=mount.outline, direct_only=self.direct_only))
                if not conventional:
                    canvas.create_polygon(*points(*(local(*point) for point in wedge.outline())),
                                          fill="#a9a5de", outline="#343454", tags=("side_probe", "wedge_body"))
                self.draw_probe_mount(canvas, points, local, wedge, hardware,
                                      self.probe_display_label(kind, label, hardware, beamsets), ("side_probe",),
                                      conventional=conventional,
                                      entry_u=(rays[0][1][1][0] - position) * direction if conventional and rays else None)
            if enabled.get() and hardware["show_wedge"]:
                for beam_color, ray in rays:
                    path = [mount.point(*point) for point in ray]
                    if joint and kind != "일반 UT" and len(path) >= 3 and not (self.direct_only or wedge.direct_preview):
                        traced = joined_beam_path(path[1], path[2], *joint)
                        if len(traced) > 1:
                            path = [path[0], *traced]
                    canvas.create_line(*points(*path), fill=beam_color,
                                       tags=("side_probe", "side_probe_beam"))
            if show_index:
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

    def piece_span(self):
        return pi * self.pipe_od.get() if self.piece_shape.get() == PIPE_SHAPE else self.piece_width.get()

    def piece_left_incline(self):
        return tan(radians(self.left_slope_angle)) if self.piece_shape.get() == "사용자 지정" else 0

    def current_t_section(self):
        return t_section(self.piece_length.get(), self.thickness.get(), self.t_dimensions, self.t_full_penetration)

    def configure_piece(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("시험체 설정")
        dialog.transient(self.root)
        footer = ttk.Frame(dialog, padding=(14, 6, 14, 10))
        footer.pack(side="bottom", fill="x")
        viewport = tk.Canvas(dialog, highlightthickness=0, background=ttk.Style(dialog).lookup("TFrame", "background"))
        scrollbar = ttk.Scrollbar(dialog, orient="vertical", command=viewport.yview)
        scrollbar.pack(side="right", fill="y")
        viewport.pack(side="left", fill="both", expand=True)
        viewport.configure(yscrollcommand=scrollbar.set)
        form = ttk.Frame(viewport, padding=14)
        content = viewport.create_window(0, 0, anchor="nw", window=form)
        form.bind("<Configure>", lambda _event: viewport.configure(scrollregion=viewport.bbox(content)))
        viewport.bind("<Configure>", lambda event: viewport.itemconfigure(content, width=event.width))

        def scroll_form(event):
            steps = -int(event.delta / 120)
            if steps:
                viewport.yview_scroll(steps, "units")
            return "break"

        dialog.bind("<MouseWheel>", scroll_form)
        geometry = ttk.LabelFrame(form, text="형상", padding=8)
        geometry.pack(fill="x")
        shape = tk.StringVar(value=self.piece_shape.get())
        modes = ttk.Frame(geometry)
        modes.pack(fill="x")
        choices = ("평판", T_SHAPE, PIPE_SHAPE, "사용자 지정")
        if self.piece_outline:
            choices += ("직접 그린 외곽선",)
        for label in choices:
            ttk.Radiobutton(modes, text=label, variable=shape, value=label).pack(side="left", padx=(0, 12))
        slopes = []
        for label, angle in (("왼쪽 판 경사각 (°)", self.left_slope_angle),
                             ("오른쪽 판 경사각 (°)", self.custom_slope_angle)):
            slope_row = ttk.Frame(geometry)
            slope_row.pack(fill="x", pady=(6, 0))
            ttk.Label(slope_row, text=label).pack(side="left")
            slope = ttk.Entry(slope_row, width=10)
            slope.pack(side="right")
            displayed_angle = f"{angle:.2f}"
            slope.insert(0, displayed_angle)
            slopes.append((slope, angle, displayed_angle))

        def update_slope_state(*_args):
            pipe = shape.get() == PIPE_SHAPE
            if shape.get() == T_SHAPE:
                t_form.pack(fill="x", pady=(8, 0), before=scan)
            else:
                t_form.pack_forget()
            for widget in (labels[4], entries[4]):
                (widget.grid_remove if pipe else widget.grid)()
            for widget in (labels[7], entries[7]):
                (widget.grid if pipe else widget.grid_remove)()
            labels[3].configure(text="벽 두께 (mm)" if pipe else "두께 (mm)")
            labels[5].configure(text="축 방향 길이 (mm)" if pipe else "전체 길이 (mm)")
            custom = shape.get() == "사용자 지정"
            help_label.configure(text=("원주 맞대기 용접 · 평면도는 외면을 펼친 전개도입니다." if pipe else
                                       "용접부 중심에서 바깥쪽으로 올라가면 양수(+), 내려가면 음수(−)입니다." if custom else
                                       "폭은 단면 밖 방향의 치수입니다. 횡파 음속은 자동 굴절에 적용됩니다."))
            for slope, _, _ in slopes:
                slope.configure(state="normal" if custom else "disabled")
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

        entries, labels = [], []
        for title, fields in (
            ("재질", (("재질명", self.material), ("종파 음속 (mm/µs)", self.compression),
                      ("횡파 음속 (mm/µs)", self.shear))),
            ("시험체 치수", (("두께 (mm)", self.thickness), ("폭 (mm)", self.piece_width),
                           ("전체 길이 (mm)", self.piece_length), ("인덱스 오프셋 (mm)", self.index_offset),
                           ("외경 OD (mm)", self.pipe_od))),
        ):
            section = ttk.LabelFrame(form, text=title, padding=8)
            section.pack(fill="x", pady=(8, 0))
            section.columnconfigure(1, weight=1)
            for row, (label, value) in enumerate(fields):
                label_widget = ttk.Label(section, text=label, width=22)
                label_widget.grid(row=row, column=0, sticky="w", pady=3)
                labels.append(label_widget)
                entry = (ttk.Combobox(section, values=(*MATERIAL_VELOCITIES, "사용자 지정"))
                         if not entries else ttk.Entry(section))
                entry.insert(0, str(value.get()))
                entry.grid(row=row, column=1, sticky="ew")
                entries.append(entry)
            if title == "재질":
                ttk.Label(section, text="참고 음속이 있으면 자동으로 채웁니다. 빈 칸은 직접 입력하고, 참고값도 보정값으로 수정할 수 있습니다.",
                          wraplength=350).grid(row=len(fields), columnspan=2, sticky="w", pady=(4, 0))

        def select_material(_event):
            material = entries[0].get()
            values = MATERIAL_VELOCITIES.get(material)
            if values is None:
                for entry in entries[1:3]:
                    entry.delete(0, "end")
                if material == "사용자 지정":
                    entries[0].delete(0, "end")
                    entries[0].focus_set()
                else:
                    entries[1].focus_set()
                return
            for entry, velocity in zip(entries[1:3], values):
                entry.delete(0, "end")
                entry.insert(0, f"{velocity:g}")

        material_name = tk.StringVar(value=entries[0].get())
        entries[0].configure(textvariable=material_name)
        entries[0].bind("<<ComboboxSelected>>", select_material)

        scan = ttk.LabelFrame(form, text="검사 경로", padding=8)
        t_form = ttk.LabelFrame(form, text="T형 · 수직판 90° · 개선각은 수평 기준", padding=8)
        bevel_modes = {"V 개선 · 양측": (True, True), "일면 개선 · 좌측": (True, False),
                       "일면 개선 · 우측": (False, True)}
        current_sides = tuple(any(self.t_dimensions[start:start + 2]) for start in (4, 7))
        ttk.Label(t_form, text="개선 형상").grid(row=0, column=0, sticky="w")
        bevel_picker = ttk.Combobox(t_form, state="readonly", values=tuple(bevel_modes))
        bevel_picker.grid(row=0, column=1, columnspan=3, sticky="ew", pady=(0, 4))
        bevel_picker.set(next((name for name, sides in bevel_modes.items() if sides == current_sides),
                              next(iter(bevel_modes))))
        t_values = []
        for index, ((_, default), value) in enumerate(zip(T_DIMENSIONS, self.t_dimensions)):
            if index >= 4 and not current_sides[(index - 4) // 3]:
                value = default
            if index in (5, 8):
                value = 90 - value
            t_values.append(tk.StringVar(value=f"{value:.12g}"))
        t_entries = []
        for index, ((label, _), value) in enumerate(zip(T_DIMENSIONS, t_values)):
            if index in (6, 9):
                continue
            row, column = divmod(len(t_entries), 2)
            ttk.Label(t_form, text=label).grid(row=row + 1, column=2 * column, sticky="w", padx=(0, 4))
            entry = ttk.Entry(t_form, textvariable=value, width=7)
            entry.grid(row=row + 1, column=2 * column + 1, padx=(0, 6))
            t_entries.append(entry)
        full_penetration = tk.BooleanVar(value=self.t_full_penetration)
        ttk.Checkbutton(t_form, text="완전용입 (개선각 유지 · 두께 끝까지 개선)", variable=full_penetration).grid(
            row=6, columnspan=4, sticky="w", pady=(4, 0))
        stored_back = next((self.t_dimensions[start + 2] for active, start in zip(current_sides, (4, 7))
                            if not active), 0)
        back_height = tk.StringVar(value=f"{stored_back:g}")
        back_label = ttk.Label(t_form, text="백 덧살 높이 (mm)")
        back_label.grid(row=7, column=0, sticky="w", pady=2)
        back_entry = ttk.Entry(t_form, textvariable=back_height, width=7)
        back_entry.grid(row=7, column=1, padx=(0, 6))
        preview = tk.Canvas(t_form, width=330, height=96, background="#fff", highlightthickness=0)
        preview.grid(row=8, columnspan=4, sticky="ew", pady=(5, 0))

        def read_t_dimensions():
            dimensions = [float(value.get()) for value in t_values[:4]]
            for enabled, start in zip(bevel_modes[bevel_picker.get()], (4, 7)):
                if enabled:
                    height, angle = (float(value.get()) for value in t_values[start:start + 2])
                    if not (height > 0 and 10 <= angle < 90):
                        raise ValueError("개선 높이는 0보다 커야 하고, 수평 기준 개선각은 10° 이상 90° 미만이어야 합니다.")
                    # Project geometry stores the bevel angle from the upright face.
                    dimensions.extend((height, 90 - angle, 0))
                else:
                    dimensions.extend((0, 0, float(back_height.get())))
            return tuple(dimensions)

        def preview_t(*_args):
            preview.delete("all")
            try:
                length, thickness = float(entries[5].get()), float(entries[3].get())
                if not (0 < length <= 10000 and 0 < thickness <= 1000):
                    raise ValueError
                plate, member, weld = t_section(length, thickness, read_t_dimensions(), full_penetration.get())
            except ValueError as error:
                message = str(error) if not str(error).startswith("could not convert") else "T형 치수를 확인하세요."
                preview.create_text(165, 48, text=message or "T형 치수를 확인하세요.", width=300, fill="#9a3412")
                return
            top = min(y for _, y in (*member, *weld))
            scale = min(310 / length, 80 / (thickness - top))
            def points(*vertices):
                return [pixel for x, y in vertices for pixel in (165 + x * scale, 8 + (y - top) * scale)]

            draw_t_section(preview, points, (plate, member, weld))

        for value in t_values:
            value.trace_add("write", preview_t)
        full_penetration.trace_add("write", preview_t)
        back_height.trace_add("write", preview_t)

        def select_bevel(_event=None):
            sides = bevel_modes[bevel_picker.get()]
            for enabled, start in zip(sides, (4, 6)):
                for entry in t_entries[start:start + 2]:
                    entry.configure(state="normal" if enabled else "disabled")
            for widget in (back_label, back_entry):
                (widget.grid_remove if all(sides) else widget.grid)()
            preview_t()

        bevel_picker.bind("<<ComboboxSelected>>", select_bevel)
        for entry in (entries[3], entries[5]):
            entry.bind("<KeyRelease>", preview_t, add="+")
        shape.trace_add("write", preview_t)
        select_bevel()
        scan.pack(fill="x", pady=(8, 0))
        direct = tk.BooleanVar(value=self.direct_only)
        longitudinal = tk.BooleanVar(value=self.direct_longitudinal)
        ttk.Checkbutton(scan, text="직사빔만 표시", variable=direct).grid(row=0, columnspan=3, sticky="w")
        ttk.Label(scan, text="탐촉자 이동 범위 · 웨지 앞 X (mm)").grid(row=1, columnspan=3, sticky="w")
        access_fields = []
        for row, (side, bounds) in enumerate(zip(("좌측 (−)", "우측 (+)"), self.direct_access), 2):
            ttk.Label(scan, text=side).grid(row=row, column=0, sticky="w")
            fields = [ttk.Entry(scan, width=10) for _ in range(2)]
            blocked = tk.BooleanVar(value=bounds == "blocked")
            for column, entry in enumerate(fields, 1):
                entry.grid(row=row, column=column, padx=4, pady=2)
                if bounds is not None and not blocked.get():
                    entry.insert(0, f"{bounds[column - 1]:g}")
            def update_access_fields(fields=fields, blocked=blocked):
                for entry in fields:
                    entry.configure(state="disabled" if blocked.get() else "normal")

            ttk.Checkbutton(scan, text="접근 불가", variable=blocked, command=update_access_fields).grid(
                row=row, column=3, sticky="w")
            update_access_fields()
            access_fields.append((fields, blocked))
        ttk.Label(scan, text="빈칸은 자동 범위. 현장 제한이 있으면 최소 X, 최대 X 순서로 입력하세요.",
                  wraplength=350).grid(row=4, columnspan=4, sticky="w")
        wave_option = ttk.Checkbutton(scan, text="직사빔에 종파 음속 사용", variable=longitudinal)
        wave_option.grid(row=5, columnspan=3, sticky="w")
        sus_wave = ttk.Label(scan, text="종파 음속 자동 적용 · 굴절각은 탐촉자·빔셋 설정값 사용", wraplength=350)
        sus_wave.grid(row=5, columnspan=3, sticky="w")

        def update_wave(*_args):
            if austenitic_longitudinal_material(material_name.get()):
                wave_option.grid_remove()
                sus_wave.grid()
            else:
                sus_wave.grid_remove()
                wave_option.grid()

        material_name.trace_add("write", update_wave)
        update_wave()

        help_label = ttk.Label(form, wraplength=350)
        help_label.pack(anchor="w", pady=(8, 0))
        shape.trace_add("write", update_slope_state)
        update_slope_state()

        def apply():
            material = entries[0].get().strip()
            outline = self.piece_outline if shape.get() == "직접 그린 외곽선" else None
            pipe = shape.get() == PIPE_SHAPE
            access = []
            try:
                for side, (fields, blocked) in zip((-1, 1), access_fields):
                    if blocked.get():
                        access.append("blocked")
                        continue
                    values = [field.get().strip() for field in fields]
                    if not any(values):
                        access.append(None)
                        continue
                    low, high = map(float, values)
                    if not -1e6 <= low <= high <= 1e6 or min(side * low, side * high) < 0:
                        raise ValueError
                    access.append((low, high))
            except ValueError:
                messagebox.showerror("접근 범위 확인", "좌측에는 음수, 우측에는 양수 X를 최소값부터 입력하세요.", parent=dialog)
                return
            try:
                compression, shear, thickness = (float(entry.get()) for entry in entries[1:4])
                width = self.piece_width.get() if pipe else float(entries[4].get())
                length, offset = (float(entry.get()) for entry in entries[5:7])
                diameter = float(entries[7].get()) if pipe else self.pipe_od.get()
                valid_thickness = (isclose(thickness, outline.maximum_thickness, rel_tol=1e-10)
                                   or 0.01 <= thickness <= MAX_PIECE_THICKNESS) if outline else (
                                       (0.01 if pipe else 5) <= thickness <= MAX_PIECE_THICKNESS)
                valid_length = ((outline and isclose(length, outline.overall_length, rel_tol=1e-10))
                                or (1 <= length <= 10000 if pipe else 160 <= length <= 1000))
                if pipe and not 2 * thickness < diameter <= 10000:
                    messagebox.showerror("파이프 외경", "외경은 벽 두께의 두 배보다 커야 하며 최대 10000 mm입니다.", parent=dialog)
                    return
                if not (material and 0 < shear <= compression <= 20 and valid_length
                        and valid_thickness and 0 < width <= 10000 and abs(offset) <= length / 2):
                    raise ValueError
            except ValueError:
                thickness_range = f"{0.01 if outline or pipe else 5}~{MAX_PIECE_THICKNESS}"
                length_range = "1~10000" if pipe else "160~1000"
                width_hint = "" if pipe else ", 폭(0 초과~10000)"
                messagebox.showerror("입력 확인", f"재질명, 음속(0 초과, 종파 ≥ 횡파, 최대 20), 길이({length_range}), 두께({thickness_range}){width_hint}, 오프셋(±길이의 절반)을 확인하세요.", parent=dialog)
                return
            if shape.get() == T_SHAPE:
                try:
                    dimensions = read_t_dimensions()
                    t_section(length, thickness, dimensions, full_penetration.get())
                except ValueError as error:
                    messagebox.showerror("T형 치수 확인", str(error), parent=dialog)
                    return
                self.t_dimensions = dimensions
                self.t_full_penetration = full_penetration.get()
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
                    angles = [angle if entry.get().strip() == displayed else float(entry.get())
                              for entry, angle, displayed in slopes]
                    if not all(-20 <= angle <= 20 for angle in angles):
                        raise ValueError
                except ValueError:
                    messagebox.showerror("경사각 확인", "오른쪽 판 경사각을 -20°~20°로 입력하세요. 양수는 위로 올라갑니다.", parent=dialog)
                    return
                self.left_slope_angle, self.custom_slope_angle = angles
            self.piece_shape.set(shape.get())
            self.direct_only, self.direct_access = direct.get(), tuple(access)
            self.direct_longitudinal = longitudinal.get()
            self.piece_outline = outline
            if outline is None:
                self.piece_outline_id = None
                self.manual_cap_draft = None
                self.thickness.set(thickness)
            self.material.set(material)
            self.compression.set(compression)
            self.shear.set(shear)
            if pipe or 160 <= length <= 1000:
                self.piece_length.set(length)
            self.piece_width.set(width)
            self.pipe_od.set(diameter)
            span = self.piece_span()
            for *_, scan_z, hardware, _beamsets in self.probes:
                if scan_z.get() > span:
                    scan_z.set(span)
                if pipe:
                    hardware.pop("side_mount", None)
            if pipe:
                haz, angle, root, gap, upper, lower = self.weld
                self.weld = (haz, angle, min(root, thickness), gap, upper, lower)
                self.side_placement = None
            self.index_offset.set(offset)
            for update in self.mount_controls.values():
                update()
            self.fit_view()
            if self.active_drawing_view() is not self.canvas:
                self.draw()
            dialog.destroy()

        ttk.Button(footer, text="적용", command=apply).pack(side="right")
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.update_idletasks()
        width = max(form.winfo_reqwidth(), t_form.winfo_reqwidth() + 28) + scrollbar.winfo_reqwidth()
        height = min(form.winfo_reqheight() + footer.winfo_reqheight(), dialog.winfo_screenheight() - 120)
        dialog.geometry(f"{width}x{height}")
        dialog.minsize(width, min(height, 350))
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

        root_limit = min(5, self.thickness.get()) if self.piece_shape.get() == PIPE_SHAPE else 5

        def read_values():
            values = tuple(float(entry.get()) for entry in inputs)
            haz, angle, root, gap, upper, lower, upper_overlap, lower_overlap = values
            if not (0 <= haz <= 30 and 0 <= angle <= 60 and 0 <= root <= root_limit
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

            incline, left_incline = self.piece_incline(), self.piece_left_incline()
            top = [(x, plate_surface(x, incline, left_incline)) for x in (-55, 0, 55)]
            bottom = [(x, y + thickness) for x, y in reversed(top)]
            preview.create_polygon(*points(*top, *bottom), fill="#fff", outline="#64748b")
            self.draw_weld(preview, points, lambda x: plate_surface(x, incline, left_incline),
                           thickness, values, overlaps)

        def apply():
            try:
                self.weld, self.cap_overlaps = read_values()
            except ValueError:
                messagebox.showerror("입력 확인", f"HAZ 0~30, 각도 0~60, 루트 높이 0~{root_limit:g}, 간격 0~20, 캡 높이 0~10, 캡 오버랩 0~20 범위로 입력하세요.", parent=dialog)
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
            return [(-half_top, surface(-half_top)), (0, 0), (half_top, surface(half_top)),
                    (half_bottom, surface(half_bottom) + shoulder_depth),
                    (half_bottom, surface(half_bottom) + thickness), (0, thickness),
                    (-half_bottom, surface(-half_bottom) + thickness),
                    (-half_bottom, surface(-half_bottom) + shoulder_depth)]

        if haz:
            canvas.create_polygon(*points(*section(lip + haz, half_gap + haz)), fill="#fef3c7", outline="")
        canvas.create_polygon(*points(*section(lip, half_gap)), fill="#dbeafe", outline="#475569")
        for x in (-lip - haz, lip + haz):
            if haz:
                canvas.create_text(*points((x, surface(x) - 4)), text="HAZ", fill="#18283c",
                                   tags=("haz_label",))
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
        piece["left_slope_angle"] = self.left_slope_angle
        piece["direct_only"] = self.direct_only
        piece["direct_longitudinal"] = self.direct_longitudinal
        piece["direct_access"] = self.direct_access
        if piece["piece_shape"] == PIPE_SHAPE:
            piece["pipe_od"] = self.pipe_od.get()
        if piece["piece_shape"] == T_SHAPE:
            piece["t_dimensions"] = self.t_dimensions
            piece["t_full_penetration"] = self.t_full_penetration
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
        probe_indices = {id(probe[-2]): index for index, probe in enumerate(self.probes)}
        measured_echoes = [
            dict(probe=probe_indices[probe_id], context=context,
                 **{field: record[field] for field in ("number", "basis", "value", "amplitude", "verification")})
            for (probe_id, context), record in self.measured_echoes.items() if probe_id in probe_indices
        ]
        return {"format": "ultrasonic-workbench", "version": PROJECT_VERSION, "piece": piece, "weld": self.weld,
                "cap_overlaps": self.cap_overlaps,
                "beams_in_caps": self.beams_in_caps, "show_auto_reinforcement": self.show_auto_reinforcement.get(),
                "reinforcement_sizes": self.reinforcement_sizes, "show_probe_index": self.show_probe_index.get(),
                "probes": probes, "next_probe": self.next_probe, "section": encode_notes(section),
                "plan": encode_notes(self.annotations[self.plan]), "scene": encode_notes(self.annotations[self.scene]), "draft": draft,
                "report_metadata": self.report_metadata.copy(), "measured_echoes": measured_echoes}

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
                require(kind in ("선", "사각형", "원", "문자", "거리 치수", "연결선", "결함선"))
                if kind == "연결선":
                    require(2 <= len(content) <= 2000)
                    content = tuple(map(point, content))
                else:
                    require(isinstance(content, str))
                    if kind == "결함선":
                        width, separator, depth = content.partition(":")
                        number(float(width), 1, 30)
                        if separator:
                            number(float(depth), 0, MAX_PIECE_THICKNESS)
                result.append(Drawing((kind, point(a), point(b), content), uid))
            return result

        version = data["version"]
        require(data["format"] == "ultrasonic-workbench" and type(version) is int and version in (1, PROJECT_VERSION))
        piece = data["piece"].copy()
        require(piece["piece_shape"] in ("평판", PIPE_SHAPE, T_SHAPE, "경사 단면", "사용자 지정", "직접 그린 외곽선"))
        pipe = piece["piece_shape"] == PIPE_SHAPE
        require(isinstance(piece["material"], str) and bool(piece["material"].strip()))
        number(piece["piece_length"], 1 if pipe else 160, 10000 if pipe else 1000)
        number(piece["piece_width"], .000001, 10000)
        number(piece["thickness"], 0.01 if pipe else 5, MAX_PIECE_THICKNESS)
        if piece["piece_shape"] == T_SHAPE:
            dimensions = piece.get("t_dimensions")
            require(isinstance(dimensions, (tuple, list)) and len(dimensions) == len(T_DIMENSIONS))
            piece["t_dimensions"] = tuple(number(value) for value in dimensions)
            piece["t_full_penetration"] = flag(piece.get("t_full_penetration", False))
            t_section(piece["piece_length"], piece["thickness"], piece["t_dimensions"], piece["t_full_penetration"])
        if pipe:
            number(piece["pipe_od"], 0.01, 10000)
            require(piece["pipe_od"] > 2 * piece["thickness"])
        span = pi * piece["pipe_od"] if pipe else piece["piece_width"]
        number(piece["compression"], .000001, 20)
        number(piece["shear"], .000001, piece["compression"])
        number(piece["index_offset"], -piece["piece_length"] / 2, piece["piece_length"] / 2)
        number(piece["custom_slope_angle"], -20, 20)
        piece.setdefault("left_slope_angle", 0.0)
        number(piece["left_slope_angle"], -20, 20)
        piece["direct_only"] = flag(piece.get("direct_only", False))
        piece["direct_longitudinal"] = flag(piece.get("direct_longitudinal", False))
        access = piece.get("direct_access", (None, None))
        require(isinstance(access, (tuple, list)) and len(access) == 2)
        if version == 1:
            # Older projects used an empty range to exclude that side from coverage.
            access = tuple("blocked" if bounds is None else bounds for bounds in access)
        for side, bounds in zip((-1, 1), access):
            if bounds is not None and bounds != "blocked":
                low, high = point(bounds)
                require(low <= high and min(side * low, side * high) >= 0)
        piece["direct_access"] = tuple(tuple(bounds) if isinstance(bounds, (list, tuple)) else bounds
                                       for bounds in access)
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
            number(probe["scan_z"], 0, span)
            hardware = probe["hardware"].copy()
            for name in ("show_wedge", "use_element_origin", "wedge_x", "wedge_xt", "wedge_z", "serial_number",
                         "manufacturer", "wedge_wave"):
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
            require(hardware["wedge_wave"] in ("", "shear", "longitudinal"))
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
                require(isinstance(beam.zone_name, str) and len(beam.zone_name) <= 120)
                for value in (beam.focus_length, beam.gate_start, beam.gate_length, beam.gate2_length):
                    number(value, 0, 1000000)
                require(number(beam.pa_display_skip, 0.5, 1.0) in (0.5, 1.0))
                require(beam.pa_crop_mode in ("skip", "distance", "time"))
                require(number(beam.pa_crop_limit, 0, 1000000) > 0)
                number(beam.spread_drop_db, -60, -0.1)
                require(beam.focus_mode in ("half_path", "true_depth", "unfolded_depth", "reflected_depth"))
                if beam.beam_count is not None:
                    integer(beam.beam_count, 1, 801)
                    require(beam.beam_count == 1 or beam.stop > beam.start)
                integer(beam.first_element, 1, hardware["elements"])
                integer(beam.aperture, 1, hardware["elements"] - beam.first_element + 1)
                number(beam.entry_offset, -22, 0)
                flag(beam.use_refraction)
                require(beam.reverse_elements is None or type(beam.reverse_elements) is bool)
                require(type(beam.ut_skip) in (int, float) and beam.ut_skip in (0.5, 1, 1.25))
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
        measured_echoes = []
        saved_echoes = data.get("measured_echoes", [])
        require(isinstance(saved_echoes, list) and len(saved_echoes) <= 10000)
        echo_ids, echo_contexts = set(), set()
        for echo in saved_echoes:
            probe_index = integer(echo["probe"], 0, len(probes) - 1)
            echo_id = integer(echo["number"], 1, 1000000000)
            require(echo_id not in echo_ids)
            echo_ids.add(echo_id)
            specimen, offset, z, direction, beam_index, angle, entry, end, beamset, wedge, longitudinal = echo["context"]
            shape, edge, depth, material, compression, shear, weld_values = specimen
            require(shape in ("평판", PIPE_SHAPE, "경사 단면", "사용자 지정"))
            require(isinstance(material, str) and bool(material) and len(material) <= 500)
            require(len(weld_values) == 6 and direction in (-1, 1))
            specimen = (shape, number(edge, .001, 10000), number(depth, .01, 1000), material,
                        number(compression, .000001, 20), number(shear, .000001, 20),
                        tuple(number(v, 0, 60) for v in weld_values))
            entry, end = point(entry), point(end)
            require(end[1] > entry[1])
            require(isinstance(beamset, str) and len(beamset) <= 500 and isinstance(wedge, str) and len(wedge) <= 500)
            context = (specimen, number(offset), number(z, 0, 100000), integer(direction, -1, 1),
                       integer(beam_index, 0, 10000), number(angle, 0, 90), entry, end, beamset, wedge,
                       flag(longitudinal))
            require((probe_index, context) not in echo_contexts)
            echo_contexts.add((probe_index, context))
            basis = echo["basis"]
            require(basis in ("표시 깊이 (mm)", "편도 음로 (mm)"))
            verification = echo.get("verification", {})
            require(isinstance(verification, dict) and
                    all(key in dict(ECHO_VERIFICATION_FIELDS) and isinstance(value, str) and len(value) <= 1000
                        for key, value in verification.items()))
            record = measured_echo_record(context, echo_id, basis, number(echo["value"], 0, 10000),
                                          number(echo["amplitude"], 0, 100), verification)
            measured_echoes.append((probe_index, context, record))
        draft = data["draft"]
        if draft is not None:
            require(draft["tool"] in DRAW_TOOLS and len(draft["original_mounts"]) == len(probes))
            draft = {"notes": notes(draft["notes"]), "vertices": list(map(point, draft["vertices"])),
                     "tool": draft["tool"], "start": None if draft["start"] is None else point(draft["start"]),
                     "original_mounts": [mount(value) for value in draft["original_mounts"]]}
        return dict(data, version=PROJECT_VERSION, piece=piece, probes=probes, weld=weld, cap_overlaps=cap_overlaps,
                    beams_in_caps=caps, reinforcement_sizes=sizes,
                    next_probe=integer(data["next_probe"], len(probes) + 1, 1000000),
                    show_auto_reinforcement=flag(data["show_auto_reinforcement"]),
                    show_probe_index=flag(data["show_probe_index"]), section=notes(data["section"]),
                    plan=notes(data["plan"]), scene=notes(data.get("scene", [])), draft=draft,
                    report_metadata=metadata, measured_echoes=measured_echoes)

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
        self.pipe_od.set(piece.get("pipe_od", DEFAULT_PIPE_OD))
        for name in ("piece_shape", "piece_length", "piece_width", "thickness", "material", "compression", "shear", "index_offset"):
            getattr(self, name).set(piece[name])
        self.piece_outline = piece["outline"]
        self.t_dimensions = piece.get("t_dimensions", tuple(value for _, value in T_DIMENSIONS))
        self.t_full_penetration = piece.get("t_full_penetration", False)
        self.piece_outline_id = piece["outline_id"]
        self.custom_slope_angle = piece["custom_slope_angle"]
        self.left_slope_angle = piece.get("left_slope_angle", 0.0)
        self.direct_only = piece.get("direct_only", False)
        self.direct_longitudinal = piece.get("direct_longitudinal", False)
        self.direct_access = piece.get("direct_access", (None, None))
        self.weld, self.beams_in_caps = data["weld"], data["beams_in_caps"]
        self.cap_overlaps = tuple(data.get("cap_overlaps", (2.0, 2.0)))
        self.reinforcement_sizes = data["reinforcement_sizes"]
        self.report_metadata = data["report_metadata"].copy()
        self.show_auto_reinforcement.set(data["show_auto_reinforcement"])
        self.show_probe_index.set(data["show_probe_index"])
        self.clear_probes()
        for probe in data["probes"]:
            self.add_probe(probe["kind"], probe["position"], saved=probe)
        for probe_index, context, record in data.get("measured_echoes", ()):
            self.measured_echoes[id(self.probes[probe_index][-2]), context] = record
        self.next_measured_echo = max((record["number"] for record in self.measured_echoes.values()), default=0) + 1
        self.next_probe = data["next_probe"]
        self.annotations[self.canvas] = data["section"][:]
        self.annotations[self.plan] = data["plan"][:]
        self.annotations[self.scene] = data["scene"][:]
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
        inspection = review_kind((probe[4] for probe in self.probes), self.report_metadata)

        def export(dialog, metadata):
            filename = filedialog.asksaveasfilename(parent=dialog, defaultextension=".html",
                                                    initialfile=f"{inspection}-검토서.html",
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

        ut_positions = tuple(dict.fromkeys(probe[5] for probe in self.probes
                                           if probe[4] == "일반 UT" and not probe[-2].get("side_mount")))
        scan_fields = (("ut_scan_near", "왕복 주사 · 근거리 위치"),
                       ("ut_scan_far", "왕복 주사 · 원거리 위치")) if not self.direct_only and len(ut_positions) >= 2 else ()
        self.metadata_dialog(f"{inspection} 검토서 출력", (*REPORT_FIELDS, *scan_fields),
                             "시험체·빔셋과 저장된 장비 설정을 가져옵니다. 빈 칸은 미확인으로 표시합니다.",
                             "HTML 저장 및 열기", export,
                             choices={"language": REPORT_LANGUAGES,
                                      **{key: ("", *ut_positions) for key, _ in scan_fields}},
                             scan_preview=bool(scan_fields))

    def configure_instrument(self):
        def apply(dialog, metadata):
            self.report_metadata = metadata
            self.drawing_status.configure(text="장비 설정 적용됨 · 프로젝트 저장 시 함께 보관")
            dialog.destroy()

        self.metadata_dialog("장비 설정", INSTRUMENT_FIELDS,
                             "실제 장비에서 확인한 값을 입력하세요. 이 값은 검토서 기록에 사용됩니다.", "적용", apply,
                             instrument_groups={"PAUT": PAUT_INSTRUMENT_PRESETS, "UT": UT_INSTRUMENT_PRESETS})

    def metadata_dialog(self, title, field_definitions, intro, button_label, callback, choices=None,
                        instrument_groups=None, scan_preview=False):
        dialog = tk.Toplevel(self.root)
        dialog.title(title)
        dialog.transient(self.root)
        form = ttk.Frame(dialog, padding=14)
        form.pack(fill="both", expand=True)
        form.columnconfigure(1, weight=1)
        ttk.Label(form, text=intro, wraplength=540).grid(row=0, columnspan=2, sticky="w", pady=(0, 8))
        fields = {}
        choices = dict(choices or {})
        group_picker = None
        reference_entries = {}
        instrument_field_widgets = {}
        if instrument_groups:
            groups = tuple(instrument_groups)
            saved_instrument = self.report_metadata.get("instrument", "")
            inferred = next((name for name, models in instrument_groups.items() if saved_instrument in models), None)
            initial_group = self.report_metadata.get("instrument_type")
            if initial_group not in groups:
                only_ut = bool(self.probes) and all(probe[4] == "일반 UT" for probe in self.probes)
                initial_group = inferred or ("UT" if only_ut else "PAUT")
            group = tk.StringVar(value=initial_group)
            fields["instrument_type"] = group
            ttk.Label(form, text="장비 종류").grid(row=1, column=0, sticky="w", padx=(0, 10), pady=3)
            group_picker = ttk.Combobox(form, textvariable=group, values=groups, state="readonly", width=45)
            group_picker.grid(row=1, column=1, sticky="ew")
            choices["instrument"] = instrument_groups[initial_group]
        for row, (key, label) in enumerate(field_definitions, 2 if group_picker else 1):
            initial = self.report_metadata.get(key, "")
            if key == "language" and initial not in REPORT_LANGUAGES:
                initial = REPORT_LANGUAGES[0]
            value = tk.StringVar(value=initial)
            field_label = ttk.Label(form, text=label)
            field_label.grid(row=row, column=0, sticky="w", padx=(0, 10), pady=3)
            control = (ttk.Combobox(form, textvariable=value, width=45, values=choices[key],
                                    state="normal" if key == "instrument" else "readonly")
                       if choices and key in choices else ttk.Entry(form, textvariable=value, width=45))
            control.grid(row=row, column=1, sticky="ew")
            fields[key] = value
            if group_picker:
                instrument_field_widgets[key] = (field_label, control)
            if key == "instrument" and group_picker:
                instrument_picker = control

                def change_instrument_group(_event):
                    options = instrument_groups[group.get()]
                    instrument_picker.configure(values=options)
                    if fields["instrument"].get() not in options:
                        fields["instrument"].set("")

                group_picker.bind("<<ComboboxSelected>>", change_instrument_group)

        if group_picker:
            def update_instrument_fields(*_args):
                conventional = group.get() == "UT"
                for key in ("sampling", "dynamic_range"):
                    for widget in instrument_field_widgets.get(key, ()):
                        if conventional:
                            widget.grid_remove()
                        else:
                            widget.grid()
                if "focus" in instrument_field_widgets:
                    instrument_field_widgets["focus"][0].configure(
                        text="게이트 (선택)" if conventional else "초점 / 게이트")

            group.trace_add("write", update_instrument_fields)
            update_instrument_fields()

        def commit():
            entered = {key: value.get().strip() for key, value in fields.items()}
            if any(len(value) > 500 for value in entered.values()):
                messagebox.showerror("입력 확인", "각 입력은 500자 이내로 작성하세요.", parent=dialog)
                return
            metadata = {key: value for key, value in self.report_metadata.items() if key not in fields}
            if instrument_groups:
                for key in fields:
                    metadata.pop(f"instrument_ref_{key}", None)
                for key, value in reference_entries.items():
                    if entered.get(key) == value:
                        metadata[f"instrument_ref_{key}"] = value
            metadata.update({key: value for key, value in entered.items() if value})
            callback(dialog, metadata)

        button_row = len(fields) + 1
        if scan_preview:
            preview = ttk.Label(form, wraplength=540, justify="left")
            preview.grid(row=button_row, columnspan=2, sticky="w", pady=(8, 0))

            def update_scan_preview(*_args):
                scan = self.ut_scan_description({key: value.get() for key, value in fields.items()})
                preview.configure(text=scan[0] if scan else
                                  "같은 UT 탐촉자의 비드 쪽 위치와 1스킵 쪽 위치를 선택하세요.")

            for key in ("ut_scan_near", "ut_scan_far"):
                fields[key].trace_add("write", update_scan_preview)
            update_scan_preview()
        if instrument_groups and "instrument" in fields:
            reference = ttk.LabelFrame(form, padding=8)
            summary = ttk.Label(reference, wraplength=525, justify="left")
            summary.pack(anchor="w", pady=2)
            sources = ttk.Frame(reference)
            sources.pack(anchor="w", pady=(4, 0))
            current_reference = None
            fill_status = ttk.Label(reference, wraplength=525, justify="left")
            fill_status.pack(anchor="w", pady=(4, 0))

            for key, field in fields.items():
                saved_reference = self.report_metadata.get(f"instrument_ref_{key}")
                if saved_reference and field.get() == saved_reference:
                    reference_entries[key] = saved_reference
                    continue
                for name, values in INSTRUMENT_REFERENCE_FIELDS.items():
                    if key in values and field.get() == f"[제조사 참고] {name} · {values[key]}":
                        value = INSTRUMENT_REFERENCE_VALUES[name][key]
                        field.set(value)
                        reference_entries[key] = value
                        break

            def fill_reference():
                applied = 0
                for key, value in INSTRUMENT_REFERENCE_VALUES[current_reference[0]].items():
                    if key in fields and not fields[key].get().strip():
                        fields[key].set(value)
                        reference_entries[key] = value
                        applied += 1
                fill_status.configure(text=f"빈 칸 {applied}개에 참고 사양을 채웠습니다." if applied else
                                      "채울 수 있는 빈 칸이 없습니다. 기존 입력은 유지했습니다.")

            ttk.Button(reference, text="참고 사양 채우기", command=fill_reference).pack(anchor="w", pady=(4, 0))

            def update_reference(*_args):
                nonlocal current_reference
                model = fields["instrument"].get().strip().upper()
                data = None
                if group.get() == "UT" and re.match(r"MASTERSCAN\s+380M?\b", model):
                    data = ("MASTERSCAN 380 / 380M", MASTERSCAN_380_SPECS, MASTERSCAN_380_SOURCES)
                elif group.get() == "PAUT" and model == PAUT_INSTRUMENT_PRESETS[0].upper():
                    data = ("OmniScan X3 64", OMNISCAN_X3_64_SPECS, OMNISCAN_X3_64_SOURCES)
                elif group.get() == "PAUT" and re.search(r"\bMX2\b", model):
                    data = ("OmniScan MX2", OMNISCAN_MX2_SPECS, OMNISCAN_MX2_SOURCES)
                if data == current_reference:
                    return
                if current_reference:
                    for key, value in reference_entries.items():
                        if key in fields and fields[key].get() == value:
                            fields[key].set("")
                    reference_entries.clear()
                current_reference = data
                if data is None:
                    reference.grid_remove()
                    return
                name, lines, links = data
                reference.configure(text=f"제조사 참고 사양 · {name}")
                summary.configure(text="\n".join(lines))
                fill_status.configure(text="빈 칸에만 값을 넣습니다. 검토서에는 참고 사양으로 표시됩니다.")
                for child in sources.winfo_children():
                    child.destroy()
                for label, url in links:
                    ttk.Button(sources, text=label, command=lambda target=url: webbrowser.open(target)).pack(side="left", padx=(0, 6))
                reference.grid(row=button_row, column=0, columnspan=2, sticky="ew", pady=(10, 0))

            fields["instrument"].trace_add("write", update_reference)
            group.trace_add("write", update_reference)
            update_reference()
        ttk.Button(form, text=button_label, command=commit).grid(row=button_row + 1, column=1, sticky="e", pady=(10, 0))
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.grab_set()

    def ut_scan_description(self, metadata):
        if self.direct_only:
            return None
        labels = [metadata.get(key) for key in ("ut_scan_near", "ut_scan_far")]
        if not any(labels):
            return None
        positions = [[probe for probe in self.probes if probe[5] == label and probe[4] == "일반 UT"
                      and not probe[-2].get("side_mount")] for label in labels]
        if any(len(matches) != 1 for matches in positions) or labels[0] == labels[1]:
            return ("왕복 주사 시작·끝 위치를 다시 지정하세요.",
                    "Select two distinct scan positions again.")
        near, far = (matches[0] for matches in positions)
        if not all(matches_probe_wave(probe[-2], self.uses_longitudinal_wave()) for probe in (near, far)):
            return ("시험체 파형과 일치하는 웨지를 지정하세요.",
                    "Select wedges matching the inspection wave mode.")
        direction = near[3]
        beam = near[-1][0]
        if (direction != far[3] or beam.start != far[-1][0].start
                or near[-2]["transducer_part"] != far[-2]["transducer_part"]
                or all(probe[-2]["serial_number"] for probe in (near, far))
                and near[-2]["serial_number"] != far[-2]["serial_number"]):
            return ("같은 모델·굴절각·주사 방향의 위치를 지정하세요. 시리얼 번호가 있으면 일치해야 합니다.",
                    "Select positions with the same model, angle and direction, and matching serial numbers when both are recorded.")

        thickness = self.thickness.get()
        outline = self.piece_outline
        filled = self.filled_butt_outline()
        if outline and not filled:
            return ("용접부 상부 형상을 확인할 수 없습니다.", "The weld top geometry is unavailable.")
        if outline:
            thickness = outline.maximum_thickness
            bounds = outline.butt_top_bounds(self.reinforcement_sizes[0])
        else:
            _, angle, root, gap, upper, _ = self.weld
            lip = gap / 2 + (thickness - root) * tan(radians(angle))
            toe = lip + (self.cap_overlaps[0] if upper else 0)
            bounds = (-toe, toe)
        paths = []
        for offset, _, color, _, kind, _, _, hardware, beamsets in (near, far):
            rays = probe_rays(offset.get(), direction, kind, color, self.thickness.get(), self.piece_incline(),
                              self.piece_length.get() / 2, beamsets=[replace(beamsets[0], ut_skip=1)],
                              pitch=hardware["pitch"], element_count=hardware["elements"],
                              wedge_speed=hardware["velocity"], part_speed=self.beam_speed(),
                              wedge=wedge_profile(hardware), caps=self.ray_caps(), outline=filled,
                              left_incline=self.piece_left_incline())
            result = next(rays, None)
            if result is None:
                return ("왕복 주사 입사점을 계산할 수 없습니다. 탐촉자 배치를 확인하세요.",
                        "Entry points are unavailable. Check the probe positions.")
            paths.append(result[1])
        near_y, far_y = (-direction * path[1][0] for path in paths)
        if not 0 < near_y < far_y:
            return ("같은 쪽에서 근거리와 원거리 위치를 순서대로 지정하세요.",
                    "Select the near and far positions in order on the same side.")
        one_skip = next((point for point, stage in paths[1].skip_marks if stage == 1), None)
        side, side_en = ("좌측", "left") if direction > 0 else ("우측", "right")
        path_text = f"Y {near_y:.2f}–{far_y:.2f} mm"
        ko = f"두께 {thickness:.2f} mm · {side} {beam.start:g}° · {path_text} 구간에서 용접선에 직각으로 왕복 주사."
        en = f"{thickness:.2f} mm thick · {side} {beam.start:g}° · reciprocating scan across the weld line over {path_text}."
        if one_skip and bounds[0] - 0.05 <= one_skip[0] <= bounds[1] + 0.05:
            return (f"{ko} 원거리 위치의 1스킵 빔이 용접부 상부에 도달.",
                    f"{en} At the far position, the full-skip beam reaches the weld top.")
        return (f"{ko} 1스킵 도달 위치 재설정 필요.",
                f"{en} Adjust the far position to bring the full-skip beam to the weld top.")

    def uses_longitudinal_wave(self):
        return (austenitic_longitudinal_material(self.material.get())
                or (self.direct_only and self.direct_longitudinal))

    def probe_uses_longitudinal_wave(self, hardware):
        return (hardware["transducer_part"] == A27_DMA_PROBE and hardware["wedge_part"] in A27_FLAT_PRESETS
                or self.uses_longitudinal_wave())

    def probe_wave_matches(self, hardware):
        return matches_probe_wave(hardware, self.probe_uses_longitudinal_wave(hardware))

    def beam_speed(self, hardware=None):
        longitudinal = self.uses_longitudinal_wave() if hardware is None else self.probe_uses_longitudinal_wave(hardware)
        return self.compression.get() if longitudinal else self.shear.get()

    def wedge_wave_notice(self):
        longitudinal = self.uses_longitudinal_wave()
        names = [probe[5] for probe in self.visible_probes()
                 if probe[1].get() and probe[-2]["show_wedge"] and not self.probe_wave_matches(probe[-2])]
        if names:
            wave = "종파" if longitudinal else "횡파"
            return f"{', '.join(names)} · {wave}용 탐촉자·웨지 설정 필요"
        return ""

    def direct_weld_reach(self, *, current=False, details=None):
        """Sample nominal axial-section reach over continuous permitted wedge travel."""
        if not self.direct_only:
            return (), None
        if self.piece_shape.get() == T_SHAPE:
            return (), ("T형 용접부의 도달도 계산은 지원하지 않습니다.",
                        "Weld reach calculation is unavailable for T-joints.")
        if self.piece_outline or self.piece_incline() or self.piece_left_incline():
            return (), ("접근 범위 도달도는 평탄한 단면에서 계산됩니다.",
                        "Access-range reach is available for flat axial sections.")
        thickness = self.thickness.get()
        edge = self.piece_length.get() / 2
        haz, bevel, root, gap, _, _ = self.weld
        shoulder = max(0, thickness - root)
        slope = tan(radians(bevel))

        def half_width(y):
            return min(edge, gap / 2 + max(0, shoulder - y) * slope)

        bands = []
        for offset, enabled, color, direction, kind, _, _, hardware, beamsets in self.visible_probes():
            bounds = self.direct_access[0 if direction > 0 else 1]
            if ((not current and bounds == "blocked") or not enabled.get() or not hardware["show_wedge"] or hardware.get("side_mount")
                    or kind == "TOFD" or not self.probe_wave_matches(hardware)):
                continue
            wedge = wedge_profile(hardware)
            front = offset.get() + direction * WEDGE_FRONT
            ranges = ((front, front),) if current else self.top_mount_ranges(direction, wedge.length)
            for start, end in ranges:
                low, high = (start, end) if current or bounds is None else (max(start, bounds[0]), min(end, bounds[1]))
                if low > high:
                    continue
                mid = (low + high) / 2
                rays = probe_rays(mid - direction * WEDGE_FRONT, direction, kind, color, thickness, 0, edge,
                                  beamsets=beamsets, pitch=hardware["pitch"], element_count=hardware["elements"],
                                  wedge_speed=hardware["velocity"], part_speed=self.beam_speed(hardware),
                                  reverse_elements=hardware["reverse_elements"], wedge=wedge, direct_only=True)
                for _, (_, entry, end_point, *_) in rays:
                    dx, dy = end_point[0] - entry[0], end_point[1] - entry[1]
                    if dy > 1e-9:
                        bands.append((entry[0] + low - mid, entry[0] + high - mid, dx / dy,
                                      end_point[1] if current else thickness))
        if details is not None:
            regions = [(name, shoulder * i / 3, shoulder * (i + 1) / 3, 0)
                       for i, name in enumerate(("용접부 상부", "용접부 중부", "용접부 하부"))]
            if root > 0:
                regions.append(("루트", shoulder, thickness, 0))
            if haz > 0:
                regions.extend((name, top, bottom, side)
                               for side, name in ((-1, "좌측 HAZ"), (1, "우측 HAZ"))
                               for top, bottom in ((0, shoulder), (shoulder, thickness)))

            def edges(y, side):
                half = half_width(y)
                if side < 0:
                    return max(-edge, -half - haz), -half
                if side > 0:
                    return half, min(edge, half + haz)
                return -half, half

            for name, top, bottom, side in regions:
                if bottom <= top:
                    continue
                left_top, right_top = edges(top, side)
                left_bottom, right_bottom = edges(bottom, side)
                hits = []
                for a, b, rate, end_depth in bands:
                    low, high = 0., min(1., (end_depth - top) / (bottom - top))
                    # Clip the depth interval against both sloping region edges.
                    for start, end in ((b + rate * top - left_top, b + rate * bottom - left_bottom),
                                       (right_top - a - rate * top, right_bottom - a - rate * bottom)):
                        change = end - start
                        if abs(change) < 1e-9:
                            if start < -1e-9:
                                high = -1.
                        elif change > 0:
                            low = max(low, -start / change)
                        else:
                            high = min(high, -start / change)
                    if low <= high:
                        hits.append((top + low * (bottom - top), top + high * (bottom - top)))
                polygon = ((left_top, top), (right_top, top), (right_bottom, bottom), (left_bottom, bottom))
                details.append((name, top, bottom, polygon, hits))
            return (), None
        if not bands:
            return (), ("계산 가능한 직사빔이 없습니다. 접근 범위와 탐촉자 설정을 확인하세요.",
                        "No direct rays available. Check access ranges and probe settings.")

        @cache
        def intervals(y):
            merged = []
            for left, right in sorted((a + rate * y, b + rate * y) for a, b, rate, _ in bands):
                if merged and left <= merged[-1][1] + 1e-8:
                    merged[-1] = merged[-1][0], max(merged[-1][1], right)
                else:
                    merged.append((left, right))
            return merged

        def reached(x, spans):
            return any(left - 1e-8 <= x <= right + 1e-8 for left, right in spans)

        depths = sorted({*(thickness * i / 24 for i in range(25)), shoulder})
        tiles = []
        for top, bottom in zip(depths, depths[1:]):
            depth = (top + bottom) / 2
            spans = intervals(depth)
            half = half_width(depth)
            if half <= 0:
                continue
            cuts = [-half, *(x for span in spans for x in span if -half < x < half), half]
            for left, right in zip(cuts, cuts[1:]):
                limits = (left / half, right / half)
                polygon = tuple((fraction * half_width(y), y)
                                for fraction, y in ((limits[0], top), (limits[1], top),
                                                    (limits[1], bottom), (limits[0], bottom)))
                tiles.append((polygon, reached((left + right) / 2, spans)))

        def status(points):
            hits = [reached(x, intervals(y)) for x, y in points]
            return (("도달", "Reached") if all(hits) else
                    ("일부 도달", "Partly reached") if any(hits) else ("미도달", "Unreached"))

        regions = [
            ("캡 하부", "Under cap", [(-half_width(0) + 2 * half_width(0) * i / 24, 0) for i in range(25)]),
            ("루트", "Root", [(half_width(y) * i / 12, y)
                            for y in depths if y >= shoulder for i in range(-12, 13)]),
        ]
        for side, ko, en in ((-1, "좌측 개선면", "Left bevel"), (1, "우측 개선면", "Right bevel")):
            if shoulder > 0:
                regions.append((ko, en, [(side * half_width(y), y) for y in depths if y <= shoulder]))
        labels = [(ko, en, *status(samples)) for ko, en, samples in regions]
        return tiles, (" · ".join(f"{ko} {ko_status}" for ko, _, ko_status, _ in labels),
                       " · ".join(f"{en}: {en_status}" for _, en, _, en_status in labels))

    def show_direct_reach_details(self, canvas, points):
        current, travel = [], []
        self.direct_weld_reach(current=True, details=current)
        self.direct_weld_reach(details=travel)
        if not travel:
            messagebox.showinfo("예상 빔 도달 상세", "평탄한 상면 단면에서 직사빔 도달 깊이를 비교할 수 있습니다.",
                                parent=canvas.winfo_toplevel())
            return "break"
        dialog = tk.Toplevel(canvas)
        dialog.title("예상 빔 도달 상세")
        dialog.transient(canvas.winfo_toplevel())
        frame = ttk.Frame(dialog, padding=12)
        frame.pack(fill="both", expand=True)
        table = ttk.Treeview(frame, columns=("region", "depth", "current", "travel"),
                             show="headings", selectmode="browse", height=len(travel))
        for key, label, width in (("region", "구간", 105), ("depth", "구간 깊이 (mm)", 120),
                                   ("current", "현재 위치", 155), ("travel", "이동 범위 전체", 155)):
            table.heading(key, text=label)
            table.column(key, width=width, anchor="center")
        table.pack(fill="both", expand=True)

        def describe(hits):
            if not hits:
                return "미도달"
            start, end = min(a for a, _ in hits), max(b for _, b in hits)
            return f"{start:.2f} ~ {end:.2f} mm"

        for index, ((_, _, _, _, current_hits), (name, top, bottom, _, travel_hits)) in enumerate(zip(current, travel)):
            table.insert("", "end", iid=str(index),
                         values=(name, f"{top:.2f} ~ {bottom:.2f}", describe(current_hits), describe(travel_hits)))
        ttk.Label(frame, text="깊이는 상면 기준입니다. 표시값은 빔이 닿은 가장 얕은·깊은 위치입니다.\n"
                              "그 사이 전체나 결함 검출을 보장하지 않습니다. 행을 선택하면 단면에서 구간을 표시합니다.",
                  wraplength=550).pack(anchor="w", pady=(8, 0))

        def highlight(_event):
            canvas.delete("reach_detail_selection")
            if table.selection():
                polygon = travel[int(table.selection()[0])][3]
                canvas.create_polygon(*points(*polygon), fill="", outline="#2563eb", width=3,
                                      tags=("reach_detail_selection",))

        def close():
            canvas.delete("reach_detail_selection")
            dialog.destroy()

        table.bind("<<TreeviewSelect>>", highlight)
        dialog.protocol("WM_DELETE_WINDOW", close)
        dialog.bind("<Escape>", lambda _event: close())
        ttk.Button(frame, text="닫기", command=close).pack(anchor="e", pady=(8, 0))
        dialog.grab_set()
        return "break"

    def review_html(self, metadata):
        selection = self.annotation_selection
        try:
            self.annotation_selection = None
            distances = self.draw(report=True)
            data = self.project_data()
            if data["piece"].get("t_full_penetration"):
                _, upright, _ = self.current_t_section()
                dimensions = list(self.t_dimensions)
                for index, (edge, _) in zip((4, 7), upright[:2]):
                    dimensions[index] = max(0.0, -dimensions[3] - max(y for x, y in upright if x == edge))
                data["piece"]["t_dimensions"] = dimensions
            inspection = review_kind((probe["kind"] for probe in data["probes"]), metadata)
            ut_entries = {index: distances[id(probe[-2])] for index, probe in enumerate(self.probes)
                          if id(probe[-2]) in distances}
            return render_review_sheet(data, metadata,
                                       section_svg(self.canvas, metadata.get("language", "한국어"), inspection),
                                       ut_entries=ut_entries, ut_scan=self.ut_scan_description(metadata),
                                       direct_reach=self.direct_weld_reach()[1],
                                       longitudinal_wave=self.uses_longitudinal_wave(),
                                       wave_mismatches={index for index, probe in enumerate(self.probes)
                                                        if not self.probe_wave_matches(probe[-2])})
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

    def scene_click(self, event):
        self.drag_origin = None
        tool = self.draw_tool.get()
        if tool == "화면 이동":
            self.start_orbit(event)
            return
        if tool not in ("선택", "결함선", "문자", "거리 치수"):
            self.drawing_status.configure(text="3D 보기에서는 결함선, 문자, 거리 치수를 넣을 수 있습니다.")
            return
        if self.scene_annotation_projection is None or abs(sin(self.pitch)) < 0.05:
            if tool == "선택":
                self.start_orbit(event)
            else:
                self.drawing_status.configure(text="오른쪽 버튼으로 돌려 시험체 윗면이 보이게 하세요.")
            return
        self.annotation_click(event)
        if tool == "선택" and self.annotation_drag is None:
            self.start_orbit(event)

    def scene_drag(self, event):
        if self.annotation_drag and self.scene_annotation_projection is not None and abs(sin(self.pitch)) >= 0.05:
            self.drag_annotation(event)
        else:
            self.orbit(event)

    def preview_scene_annotation(self, event):
        canvas = self.scene
        canvas.delete("annotation_preview")
        if (self.annotation_start and self.annotation_start[0] is canvas
                and self.scene_annotation_projection is not None and abs(sin(self.pitch)) >= 0.05):
            point = self.constrain_point(canvas, self.annotation_point(event))
            draft = (self.draw_tool.get(), self.annotation_start[1], point, "")
            self.paint_annotation(canvas, draft, "#64748b", ("annotation_preview",))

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
        self.scene_annotation_projection = None
        width, height = canvas.winfo_width(), canvas.winfo_height()
        if min(width, height) < 100:
            return
        edge, span = self.piece_length.get() / 2, self.piece_span()
        radius = self.pipe_od.get() / 2 if self.piece_shape.get() == PIPE_SHAPE else 0
        outline = self.piece_outline
        left_x, right_x = self.part_x_limits()
        thickness = self.thickness.get()
        incline = self.piece_incline()
        left_incline = self.piece_left_incline()
        reach = max((abs(probe[0].get()) + probe[-2]["wedge_length"] for probe in self.probes), default=0)
        height_limit = max((probe[-2]["wedge_height"] for probe in self.probes), default=32)
        radial_extent = hypot(span / 2, height_limit + 15 + edge * max(abs(incline), abs(left_incline)) +
                              (max(abs(y) for _, y in (*outline.top, *outline.bottom)) if outline else 0))
        extent = hypot(max(abs(left_x), abs(right_x), reach), radius + height_limit + 15 if radius else radial_extent)
        scale = (min(width, height) - 70) / (2 * extent) * self.view_zoom[canvas]
        cy, sy = cos(self.yaw), sin(self.yaw)
        cp, sp = cos(self.pitch), sin(self.pitch)

        def project(x, depth, z):
            if radius:
                azimuth = z / radius
                radial = radius - depth
                z, depth = radial * sin(azimuth), -radial * cos(azimuth)
            else:
                z -= span / 2
                depth -= thickness / 2
            across = cy * x - sy * z
            away = sy * x + cy * z
            return width / 2 + across * scale, height / 2 + (depth * cp - away * sp) * scale

        ox, oy = project(0, 0, 0)
        self.scene_annotation_projection = (ox, oy, cy * scale, -sy * sp * scale,
                                            -sy * scale, -cy * sp * scale, cp * scale)

        def line(vertices, **style):
            canvas.create_line(*(pixel for vertex in vertices for pixel in project(*vertex)), **style)

        def ring(x, depth, **style):
            line(((x, depth, span * i / 72) for i in range(73)), **style)

        def surface(x):
            return PlateOutline.height(outline.member_at(x).top, x) if outline else plate_surface(x, incline, left_incline)

        filled_butt = self.filled_butt_outline()
        if radius:
            for x in (-edge, edge):
                for depth in (0, thickness):
                    ring(x, depth, fill="#475569", tags=("pipe_end",))
            for i in range(12):
                z = span * i / 12
                line(((-edge, 0, z), (edge, 0, z)), fill="#94a3b8", tags=("pipe_surface",))
        elif outline:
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
        if radius:
            cap_half = min(edge, lip + (self.cap_overlaps[0] if upper_cap else 0))
            for x, depth in ((-cap_half, 0), (0, -upper_cap), (cap_half, 0)):
                ring(x, depth, fill=weld_color, width=2, tags=("pipe_weld",))
            if gap:
                root_color = "#9a3412"
                for x in (-half_gap, half_gap):
                    ring(x, thickness, fill=root_color, width=2, dash=(4, 3), tags=("pipe_root_gap",))
                px, py = project(0, thickness, 0)
                anchor_x, anchor_y = px + 25, py - 27
                canvas.create_line(px, py, anchor_x, anchor_y, fill=root_color, tags=("pipe_root_gap",))
                canvas.create_text(anchor_x + 4, anchor_y, anchor="w", fill=root_color,
                                   text=f"내벽 루트 갭 {gap:.2f} mm", tags=("pipe_root_gap",))
        for side in (() if outline or radius else (-1, 1)):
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
            if cap and not outline and not radius:
                for z in (0, span):
                    line([(x, surface(x) + depth + cap * (1 - (x / half_span) ** 2), z)
                          for x in (half_span * step / 12 for step in range(-12, 13))],
                         fill=weld_color, tags=("weld_side",))
        root_summaries = []
        show_beams = self.show_scene_beams.get()
        check_root = not outline and not (incline or left_incline)
        scan_start_markers = []
        for offset, enabled, color, direction, kind, label, scan_z, hardware, beamsets in self.visible_probes():
            if hardware.get("side_mount"):
                continue
            x = offset.get()
            near_z = min(scan_z.get(), span)
            far_z = near_z + hardware["wedge_width"] if radius else min(near_z + hardware["wedge_width"], span)
            center_z = (near_z + far_z) / 2
            wedge = wedge_profile(hardware)
            conventional = kind == "일반 UT"
            rays = []
            ray_options = dict(pitch=hardware["pitch"], element_count=hardware["elements"],
                               wedge_speed=hardware["velocity"], part_speed=self.beam_speed(hardware),
                               reverse_elements=hardware["reverse_elements"], wedge=wedge,
                               caps=self.ray_caps(), outline=filled_butt or outline, left_incline=left_incline,
                               direct_only=self.direct_only)
            matching_wave = self.probe_wave_matches(hardware)
            if hardware["show_wedge"]:
                if (conventional or (show_beams and enabled.get())) and matching_wave:
                    rays = list(probe_rays(x, direction, kind, color, thickness, incline, edge,
                                           include_sweep_edges=True, beamsets=beamsets, **ray_options))
                entry_u = (rays[0][1][1][0] - x) * direction if conventional and rays else None
                profiles = ((wedge.compact_housing(entry_u), "transducer_body"),) if conventional else (
                    (wedge.outline(), "wedge_body"),
                    (wedge.transducer_outline(hardware["pitch"], hardware["elements"]), "transducer_body"))
                body_faces = ((center_z - 7, center_z + 7) if radius else
                              (max(0, center_z - 7), min(span, center_z + 7))) if conventional else (near_z, far_z)
                for profile, tag in profiles:
                    vertices = [(x + direction * u, depth) for u, depth in (*profile, profile[0])]
                    for z in body_faces:
                        line([(px, surface(px) + depth, z) for px, depth in vertices], fill=color, tags=(tag,))
                    for px, depth in vertices[:-1]:
                        line([(px, surface(px) + depth, z) for z in body_faces], fill=color, tags=(tag,))
                if conventional:
                    for z in body_faces:
                        sole = [(x + direction * u, depth) for u, depth in wedge.housing_sole_line(entry_u)]
                        line([(px, surface(px) + depth, z) for px, depth in sole],
                             fill=color, tags=("transducer_body",))
                label_x = x + direction * entry_u if entry_u is not None else x
                label_height = 11 if conventional else wedge.height
                canvas.create_text(*project(label_x, surface(label_x) - label_height - 5, center_z),
                                   text=self.probe_display_label(kind, label, hardware, beamsets),
                                   fill="#18283c", tags=("probe_label",))
                rear_x = x + direction * (wedge.rear - 8)
                rear_x = max(left_x, min(right_x, rear_x))
                scan_start_markers.append((rear_x, center_z, direction))
            if show_beams and enabled.get() and hardware["show_wedge"] and matching_wave:
                for ray_color, ray in rays:
                    line([(px, depth, center_z) for px, depth in ray], fill=ray_color, width=2, tags=("scene_beam",))
                if check_root and kind not in ("일반 UT", "TOFD"):
                    for index, beamset in enumerate(beamsets):
                        direct, reflected = [], []
                        beam_color = beamset_color(index, color)
                        for angle in beamset.angles():
                            single = replace(beamset, start=angle, stop=angle)
                            result = next(probe_rays(x, direction, kind, beam_color, thickness, incline, edge,
                                                     beamsets=[single], **ray_options), None)
                            if result is None:
                                continue
                            _, ray = result
                            legs = zip(ray[1:], ray[2:])
                            for leg, ((a, b), angles) in enumerate(zip(legs, (direct, reflected))):
                                if not crosses_root_land(a, b, thickness, root, gap):
                                    continue
                                angles.append(angle)
                                line([(px, depth, center_z) for px, depth in (a, b)], fill=beam_color,
                                     width=3, dash=(5, 3) if leg else (), tags=("scene_root_beam",))

                        def describe(angles):
                            if not angles:
                                return "통과 없음"
                            if len(angles) > 1 and isclose(angles[-1] - angles[0], beamset.angle_interval() * (len(angles) - 1)):
                                return f"{angles[0]:g}°~{angles[-1]:g}°"
                            return ", ".join(f"{angle:g}°" for angle in angles)

                        name = f"{label} · 빔셋 {index + 1}" if len(beamsets) > 1 else label
                        summary = f"{name}   직접 {describe(direct)}"
                        if not self.direct_only:
                            summary += f"   /   저면 반사 {describe(reflected)}"
                        root_summaries.append(summary)
        if scan_start_markers:
            marker_color = "#15803d"

            def start_direction_marker(x, marker_z, direction):
                style = dict(fill=marker_color, width=3, arrow="last", arrowshape=(8, 10, 4),
                             tags=("scan_start_direction",))
                origin = project(x, surface(x), marker_z)
                left_limit, right_limit = self.part_x_limits()
                weld_x = max(left_limit, min(right_limit, x + direction * 20))
                lateral_candidates = {max(0, marker_z - 20), min(span, marker_z + 20)} - {marker_z}
                lateral_z = max(lateral_candidates,
                                key=lambda candidate: project(x, surface(x), candidate)[0],
                                default=marker_z)
                if abs(weld_x - x) >= 2:
                    canvas.create_line(*origin, *project(weld_x, surface(weld_x), marker_z), **style)
                if abs(lateral_z - marker_z) >= 2:
                    canvas.create_line(*origin, *project(x, surface(x), lateral_z), **style)

            for rear_x, marker_z, direction in scan_start_markers:
                start_direction_marker(rear_x, marker_z, direction)
        title = "파이프 · 원주 맞대기 용접 · " if radius else ""
        beam_hint = " · PA 빔셋별 최저·중간·최고 표시각" if show_beams else ""
        mode = " · 직사빔" if show_beams and self.direct_only else ""
        canvas.create_text(12, 12, text=title + "우클릭 드래그 회전 · 휠 확대/축소" + beam_hint + mode,
                           anchor="nw", fill="#334155")
        if root_summaries:
            legend = "루트 통과 직사빔" if self.direct_only else "루트 통과 중심선 · 직접 실선 / 반사 점선"
            canvas.create_text(12, 32, text=legend + "\n" + "\n".join(root_summaries),
                               anchor="nw", justify="left", fill="#334155", tags=("scene_root_summary",))
        notice = self.wedge_wave_notice()
        if notice:
            canvas.create_text(12, height - 12, text=notice, anchor="sw", fill="#9a3412", tags=("wedge_wave_notice",))
        self.render_annotations(canvas)

    def draw_plan(self, _event=None):
        canvas = self.plan
        canvas.delete("all")
        width, height = canvas.winfo_width(), canvas.winfo_height()
        if width < 100 or height < 100:
            return
        left_x, right_x = self.part_x_limits()
        pipe = self.piece_shape.get() == PIPE_SHAPE
        length, span = 2 * max(abs(left_x), abs(right_x)), self.piece_span()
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
        left_incline = self.piece_left_incline()
        for probe_offset, enabled, color, direction, kind, label, scan_z, hardware, beamsets in self.visible_probes():
            if hardware.get("side_mount"):
                continue
            near_z = scan_z.get() % span if pipe else min(scan_z.get(), span)
            far_z = near_z + hardware["wedge_width"]
            if not pipe:
                far_z = min(far_z, span)
            base_y, body_top = z(near_z), z(far_z)
            center_z = (near_z + far_z) / 2
            scan_y = z(center_z % span if pipe else center_z)
            position = probe_offset.get()
            wedge = wedge_profile(hardware)
            if hardware["show_wedge"]:
                tail, nose = sorted((x(position + direction * wedge.rear), x(position + direction * WEDGE_FRONT)))
                spans = [(near_z, far_z)]
                if pipe and far_z > span:
                    spans = [(near_z, span), (0, far_z - span)] if far_z - near_z < span else [(0, span)]
                for a, b in spans:
                    canvas.create_rectangle(tail, z(b), nose, z(a), fill="#dcd9f2",
                                            outline=color, tags=("plan_probe", "wedge_body"))
                canvas.create_text((tail + nose) / 2, max(top, min(z(b) for _, b in spans)) - 8,
                                   text=label, anchor="s", fill="#18283c", tags=("plan_probe", "probe_label"))
            if enabled.get() and hardware["show_wedge"] and self.probe_wave_matches(hardware):
                lane_y = scan_y - direction * min(7, (base_y - body_top) / 4)
                for beam_color, ray in probe_rays(position, direction, kind, color,
                                                   self.thickness.get(), incline, length / 2,
                                                   representative=True, beamsets=beamsets, pitch=hardware["pitch"],
                                                   element_count=hardware["elements"], wedge_speed=hardware["velocity"],
                                                   part_speed=self.beam_speed(hardware), reverse_elements=hardware["reverse_elements"],
                                                   wedge=wedge, caps=self.ray_caps(), outline=filled_butt or self.piece_outline,
                                                   left_incline=left_incline, direct_only=self.direct_only):
                    if len(ray) < 3:
                        continue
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
        span_label = "외주 " if pipe else ""
        canvas.create_text(left - 19, (top + bottom) / 2, text=f"{span_label}{span:.2f} mm", angle=90, fill="#27704b")
        if pipe:
            canvas.create_text(44, 15, text="파이프 외면 전개도 · Z는 외주를 따른 거리", anchor="nw", fill="#334155")
        if canvas.find_withtag("plan_beam"):
            guide = ("직사빔 투영   ● 입사점" if self.direct_only else
                     "대표 빔 투영   ● 입사점   ◇ 반사점   점선 → 반사 이후   (좌우 표시 간격은 실제 Z와 무관)")
            canvas.create_text(44, height - 12, anchor="sw", fill="#334155",
                               text=guide)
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
            (offset.get() + direction * WEDGE_FRONT, color, self.probe_display_label(kind, label, hardware, beamsets))
            for offset, _, color, direction, kind, label, _, hardware, beamsets in self.visible_probes()
            if kind != "일반 UT" and not hardware.get("side_mount")
        ]

    def ut_entry_probes(self):
        if self.piece_outline is not None and self.piece_outline.butt_gap is None:
            return set()
        return {id(hardware) for _, _, _, _, kind, _, _, hardware, beamsets in self.visible_probes()
                if kind == "일반 UT" and hardware["show_wedge"] and not hardware.get("side_mount") and beamsets}

    def edit_measured_echo(self, probe_id, context):
        key = context[0]
        dialog = tk.Toplevel(self.root)
        dialog.title("실측 지시 등록")
        dialog.transient(self.root)
        frame = ttk.Frame(dialog, padding=12)
        frame.pack(fill="both", expand=True)
        record_key = (probe_id, key)
        existing = self.measured_echoes.get(record_key)
        basis = tk.StringVar(value=existing["basis"] if existing else "표시 깊이 (mm)")
        value = tk.StringVar(value=str(existing["value"]) if existing else "")
        amplitude = tk.StringVar(value=str(existing["amplitude"]) if existing else "")
        ttk.Label(frame, text="현재 탐촉자 위치·선택 각도와 같은 장비 지시를 입력하세요.").grid(
            row=0, columnspan=2, sticky="w", pady=(0, 8))
        ttk.Label(frame, text="장비 축").grid(row=1, column=0, sticky="w")
        ttk.Combobox(frame, textvariable=basis, state="readonly",
                     values=("표시 깊이 (mm)", "편도 음로 (mm)")).grid(row=1, column=1, sticky="ew")
        for row, (label, variable) in enumerate((("장비 지시값 (mm)", value), ("진폭 (% FSH)", amplitude)), 2):
            ttk.Label(frame, text=label).grid(row=row, column=0, sticky="w", padx=(0, 8), pady=3)
            ttk.Entry(frame, textvariable=variable).grid(row=row, column=1, sticky="ew")

        def save():
            try:
                reading, strength = float(value.get()), float(amplitude.get())
                if not (isfinite(reading) and 0 <= reading <= 10000 and 0 <= strength <= 100):
                    raise ValueError
            except ValueError:
                messagebox.showerror("실측값 확인", "지시값은 0~10000 mm, 진폭은 0~100%로 입력하세요.", parent=dialog)
                return
            number = existing["number"] if existing else self.next_measured_echo
            if existing is None:
                if len(self.measured_echoes) >= 10000:
                    messagebox.showerror("등록 한도", "프로젝트당 실측 지시를 10,000개까지 등록할 수 있습니다.",
                                         parent=dialog)
                    return
                self.next_measured_echo += 1
            self.measured_echoes[record_key] = measured_echo_record(
                key, number, basis.get(), reading, strength, existing["verification"] if existing else {})
            dialog.destroy()
            self.draw()

        def clear():
            self.measured_echoes.pop(record_key, None)
            dialog.destroy()
            self.draw()

        actions = ttk.Frame(frame)
        actions.grid(row=4, columnspan=2, sticky="e", pady=(8, 0))
        ttk.Button(actions, text="현재 위치·각도 지우기", command=clear).pack(side="left")
        ttk.Button(actions, text="취소", command=dialog.destroy).pack(side="left", padx=5)
        ttk.Button(actions, text="등록", command=save).pack(side="left")
        dialog.bind("<Return>", lambda _event: save())
        dialog.grab_set()
        return "break"

    def show_measured_echo_list(self, records):
        dialog = tk.Toplevel(self.root)
        dialog.title("실측 지시·검증 기록")
        dialog.transient(self.root)
        frame = ttk.Frame(dialog, padding=12)
        frame.pack(fill="both", expand=True)
        table = ttk.Treeview(frame, columns=("direction", "angle", "z", "input", "amp", "x", "y", "verification"),
                             show="tree headings", height=max(3, min(12, len(records))), selectmode="browse")
        table.heading("#0", text="번호")
        table.column("#0", width=55, anchor="center")
        for column, title, size in (("direction", "입사측", 70), ("angle", "각도", 60), ("z", "주사 Z", 70),
                                    ("input", "장비 지시 (mm)", 150), ("amp", "% FSH", 65),
                                    ("x", "환산 X (mm)", 92), ("y", "깊이 Y (mm)", 92),
                                    ("verification", "검증 메모", 85)):
            table.heading(column, text=title)
            table.column(column, width=size, anchor="center")
        table.pack(fill="both", expand=True)
        keys = {}
        for key, record in records:
            iid = str(record["number"])
            keys[iid] = key
            x = f"{record['x']:+.2f}" if record["on_first_leg"] else "직사 범위 밖"
            side = "좌측" if record["direction"] > 0 else "우측"
            table.insert("", "end", iid=iid, text=f"M{iid}",
                         values=(side, f"{record['angle']:g}°", f"{record['scan_z']:.2f}",
                                 f"{record['basis']} {record['value']:.2f}", f"{record['amplitude']:g}",
                                 x, f"{record['depth']:.2f}", "기록 있음" if record["verification"] else "—"))
        ttk.Label(frame, text="환산 X·Y는 각 지시를 직사 경로로 해석한 위치입니다. 결함 유무는 판정하지 않습니다.",
                  wraplength=590).pack(anchor="w", pady=(8, 0))

        def remove_selected():
            if table.selection():
                iid = table.selection()[0]
                self.measured_echoes.pop(keys[iid], None)
                table.delete(iid)
                self.draw()

        def edit_verification(_event=None):
            if not table.selection():
                return
            iid = table.selection()[0]
            record = self.measured_echoes[keys[iid]]
            editor = tk.Toplevel(dialog)
            editor.title(f"M{iid} · 검증 기록")
            editor.transient(dialog)
            fields = ttk.Frame(editor, padding=12)
            fields.pack(fill="both", expand=True)
            inputs = {}
            for key, label in ECHO_VERIFICATION_FIELDS:
                ttk.Label(fields, text=label).pack(anchor="w")
                field = tk.Text(fields, width=54, height=2, wrap="word")
                field.pack(fill="x", pady=(2, 7))
                field.insert("1.0", record["verification"].get(key, ""))
                inputs[key] = field

            def close():
                editor.destroy()
                dialog.grab_set()

            def save():
                values = {key: field.get("1.0", "end-1c").strip() for key, field in inputs.items()}
                if any(len(value) > 1000 for value in values.values()):
                    messagebox.showerror("검증 기록 확인", "각 항목은 1,000자까지 입력할 수 있습니다.", parent=editor)
                    return
                record["verification"] = {key: value for key, value in values.items() if value}
                table.set(iid, "verification", "기록 있음" if record["verification"] else "—")
                close()
                self.draw()

            editor.protocol("WM_DELETE_WINDOW", close)
            actions = ttk.Frame(fields)
            actions.pack(anchor="e")
            ttk.Button(actions, text="취소", command=close).pack(side="left", padx=4)
            ttk.Button(actions, text="기록 반영", command=save).pack(side="left")
            editor.grab_set()
            inputs["rescan"].focus_set()

        actions = ttk.Frame(frame)
        actions.pack(anchor="e", pady=(8, 0))
        ttk.Button(actions, text="검증 기록…", command=edit_verification).pack(side="left")
        ttk.Button(actions, text="선택 지시 삭제", command=remove_selected).pack(side="left", padx=5)
        ttk.Button(actions, text="닫기", command=dialog.destroy).pack(side="left")
        table.bind("<Double-1>", edit_verification)
        dialog.grab_set()
        return "break"

    def draw_measured_echo_locations(self, canvas, points, width, height, records, current):
        if not records:
            return
        tags = ("measured_echo_locations",)
        for _, record in records:
            if not record["on_first_leg"]:
                continue
            x, y = points((record["x"], record["depth"]))
            left_side = record["direction"] > 0
            color = "#0f766e" if left_side else "#1d4ed8"
            if left_side:
                canvas.create_oval(x - 4, y - 4, x + 4, y + 4, fill="#fff", outline=color, width=2, tags=tags)
            else:
                canvas.create_rectangle(x - 4, y - 4, x + 4, y + 4, fill="#fff", outline=color, width=2, tags=tags)
            if record is current:
                canvas.create_oval(x - 7, y - 7, x + 7, y + 7, outline=color, tags=tags)
            up = (record["number"] % 3) * 12
            label_y = y - 9 - up if left_side else y + 9 + up
            anchor = "s" if left_side else "n"
            canvas.create_text(x, label_y, anchor=anchor, text=f"M{record['number']}", fill=color, tags=tags)
        list_tag = "measured_echo_list"
        canvas.create_text(width - 20, height - 12, anchor="se", fill="#1d4ed8",
                           text=f"같은 주사 Z의 실측 지시 {len(records)}개 · 목록…",
                           tags=(*tags, list_tag))
        canvas.tag_bind(list_tag, "<Button-1>", lambda _event: self.show_measured_echo_list(records))

    @staticmethod
    def draw_measured_echo(canvas, width, height, label, angle, thickness, references, measurement,
                           edit_measurement, selected, select_reference, converted_selected):
        panel_height = 351
        if width < 510 or height < 43 + panel_height:
            return
        right, top = width - 16, 43
        left = right - min(410, max(300, width // 3))
        bottom = top + panel_height
        x0, x1, y0, y1 = left + 42, right - 16, top + 94, top + 174
        depth = measurement["depth"]
        limit = max(thickness, depth, *(mixed or y for _, y, mixed in references)) * 1.03
        tags = ("measured_ascan",)
        canvas.create_rectangle(left, top, right, bottom, fill="#102033", outline="#45617c", tags=tags)
        canvas.create_text(left + 12, top + 9, anchor="nw", text=f"실측 에코 비교 · {label} {angle:g}°",
                           fill="#f1f5f9", tags=tags)
        canvas.create_text(left + 12, top + 31, anchor="nw",
                           text=f"M{measurement['number']} · {measurement['basis']} {measurement['value']:.2f}"
                                f" · {measurement['amplitude']:g}% FSH",
                           fill="#a7f3d0", tags=tags)
        for value in (0, 50, 100):
            py = y1 - (y1 - y0) * value / 100
            canvas.create_line(x0, py, x1, py, fill="#334b62", tags=tags)
            canvas.create_text(x0 - 5, py, anchor="e", text=f"{value}%", fill="#b9c9da", tags=tags)
        for fraction in (0, .25, .5, .75, 1):
            px = x0 + (x1 - x0) * fraction
            canvas.create_text(px, y1 + 4, anchor="n", text=f"{limit * fraction:.1f}", fill="#b9c9da", tags=tags)
        for converted, color, label_y, spacing in ((False, "#cbd5e1", y0 - 9, 26),
                                                    (True, "#67e8f9", y0 - 27, 66)):
            lines = sorted((mixed if converted else y, number)
                           for number, y, mixed in references if not converted or mixed is not None)
            next_label_x = x0 + spacing / 2
            for i, (reference, number) in enumerate(lines):
                px = x0 + (x1 - x0) * reference / limit
                label_x = max(next_label_x, min(px, x1 - spacing * (len(lines) - i - .5)))
                next_label_x = label_x + spacing
                tag = f"measured_reference_{'mixed' if converted else 'direct'}_{number}"
                mark_tags = (*tags, tag)
                selected_line = number == selected and converted == converted_selected
                canvas.create_line(px, y0, px, y1, fill=color, width=2 if selected_line else 1,
                                   dash=(2, 4), tags=mark_tags)
                canvas.create_line(px, y0, label_x, label_y + 3, fill=color, tags=mark_tags)
                canvas.create_text(label_x, label_y, anchor="s", text=f"{number} 변환" if converted else number,
                                   fill=color, tags=mark_tags)
                canvas.tag_bind(tag, "<Button-1>",
                                lambda _event, n=number, mode=converted: select_reference(n, mode))
        mx = x0 + (x1 - x0) * depth / limit
        my = y1 - (y1 - y0) * measurement["amplitude"] / 100
        canvas.create_line(mx, y1, mx, my, fill="#6ee7b7", width=3, tags=tags)
        canvas.create_oval(mx - 3, my - 3, mx + 3, my + 3, fill="#6ee7b7", outline="", tags=tags)
        canvas.create_text(min(x1 - 15, max(x0 + 15, mx)), max(y0 + 9, my - 7), anchor="s",
                           text=f"M{measurement['number']}", fill="#6ee7b7", tags=tags)
        canvas.create_text(left + 12, y1 + 23, anchor="nw", text=f"표시 깊이 {depth:.2f} mm · 차이 = 실측 − 기준",
                           fill="#e2e8f0", tags=tags)
        for i, (number, y, mixed) in enumerate(references):
            text = f"{number} 깊이 {depth - y:+.2f} mm"
            if mixed is not None:
                text += f"    변환 가정 {depth - mixed:+.2f} mm"
            canvas.create_text(left + 12, y1 + 44 + 17 * i, anchor="nw", text=text, fill="#cbd5e1", tags=tags)
        canvas.create_text(left + 12, y1 + 97, anchor="nw",
                           text="회색: 기준 깊이 · 하늘색: 변환 귀환 가정",
                           fill="#b9c9da", tags=tags)
        for number, y, mixed in references:
            if number == selected:
                detail = (f"{number} 변환 가정 표시 깊이 {mixed:.2f} mm · 실제 기준 깊이 {y:.2f} mm"
                          if converted_selected and mixed is not None else f"{number} 단면 기준 깊이 {y:.2f} mm")
                canvas.create_text(left + 12, y1 + 116, anchor="nw", text=detail, width=right - left - 24,
                                   fill="#a5f3fc" if converted_selected else "#e2e8f0", tags=tags)
                break
        canvas.create_text(left + 12, bottom - 31, anchor="sw", text="지시 비교용 · 결함 유무 판정 아님",
                           fill="#fcd9a3", tags=tags)
        canvas.create_text(left + 12, bottom - 8, anchor="sw", text="현재 지시 수정 / 지우기…", fill="#93c5fd",
                           tags=(*tags, "edit_measured_echo"))
        canvas.tag_bind("edit_measured_echo", "<Button-1>", lambda _event: edit_measurement())

    @staticmethod
    def draw_virtual_ascan(canvas, width, height, label, angle, thickness, references, selected, *,
                           select_reference, noise_example=False, edit_measurement=None, measurement=None,
                           converted_selected=False, gate_depths=()):
        if measurement is not None:
            Viewer.draw_measured_echo(canvas, width, height, label, angle, thickness, references, measurement,
                                      edit_measurement, selected, select_reference, converted_selected)
            return
        if not references:
            if edit_measurement and width >= 510:
                tag = "enter_measured_echo"
                canvas.create_text(width - 22, 52, anchor="ne", text="현재 위치·각도 지시 등록…",
                                   fill="#1d4ed8", tags=(tag,))
                canvas.tag_bind(tag, "<Button-1>", lambda _event: edit_measurement())
            return
        _, depth, displayed_depth = next(ref for ref in references if ref[0] == selected)
        panel_height = 386 if displayed_depth is not None else 246
        panel_height += 23 if edit_measurement else 0
        panel_height += 20 if noise_example else 0
        if width < 510 or height < 43 + panel_height or thickness <= 0:
            return
        panel_width = min(375, max(255, width // 3))
        right, top = width - 16, 43
        left = right - panel_width
        bottom = top + panel_height
        x0, x1 = left + 45, right - 16
        y0, y1 = top + 86, top + 199
        tags = ("virtual_ascan",)
        canvas.create_rectangle(left, top, right, bottom, fill="#102033", outline="#45617c", tags=tags)
        canvas.create_text(left + 12, top + 10, anchor="nw", text=f"가상 A스캔 · {label} {angle:g}°",
                           fill="#f1f5f9", tags=tags)
        description = "중심부 가정 반사체" if selected == "②" else "융합선 가정 지시"
        canvas.create_text(left + 12, top + 32, anchor="nw", text=f"{selected} {description} · 실측 아님",
                           fill="#b9c9da", tags=tags)
        available = {number for number, _, _ in references}
        for i, number in enumerate(("①", "②", "③")):
            bx = right - 72 + 25 * i
            button_tag = f"ascan_pick_{i}"
            button_tags = (*tags, button_tag)
            canvas.create_rectangle(bx - 10, top + 7, bx + 10, top + 27,
                                    fill="#315a78" if number == selected else "#182d42",
                                    outline="#45617c", tags=button_tags)
            canvas.create_text(bx, top + 17, text=number,
                               fill="#e2e8f0" if number in available else "#718398", tags=button_tags)
            if number in available:
                canvas.tag_bind(button_tag, "<Button-1>", lambda _event, n=number: select_reference(n))
            else:
                canvas.tag_unbind(button_tag, "<Button-1>")
        canvas.create_text(x0, y0 - 7, anchor="sw", text="진폭 (%)", fill="#d7e3ee", tags=tags)
        furthest = max((displayed_depth or 0, *(mixed or y for _, y, mixed in references)))
        depth_limit = max(thickness, furthest * 1.05)
        for start_depth, end_depth, color in gate_depths:
            start_x = x0 + clamp(start_depth / depth_limit, 0, 1) * (x1 - x0)
            end_x = x0 + clamp(end_depth / depth_limit, 0, 1) * (x1 - x0)
            if end_x > start_x:
                canvas.create_rectangle(start_x, y0, end_x, y1, fill=color, stipple="gray25", width=0, tags=tags)
        for amplitude in (0, 20, 40, 60, 80, 100):
            py = y1 - amplitude / 100 * (y1 - y0)
            canvas.create_line(x0, py, x1, py, fill="#516a82" if amplitude == 80 else "#2b425a",
                               dash=(3, 3) if amplitude == 80 else (), tags=tags)
            canvas.create_text(x0 - 5, py, anchor="e", text=str(amplitude), fill="#b9c9da", tags=tags)
        for fraction in (0, .25, .5, .75, 1):
            px = x0 + fraction * (x1 - x0)
            canvas.create_line(px, y0, px, y1, fill="#2b425a", tags=tags)
            canvas.create_text(px, y1 + 4, anchor="n", text=f"{depth_limit * fraction:.1f}",
                               fill="#b9c9da", tags=tags)
        if noise_example:
            # Fictional echoes at reproducible positions, including outside the two references.
            echoes = [(fraction * depth_limit, amplitude)
                      for fraction, amplitude in ((.08, 5), (.17, 10), (.29, 6), (.41, 13),
                                                  (.61, 7), (.76, 12), (.86, 6), (.94, 9))]
            if displayed_depth is not None and abs(displayed_depth - depth) > depth_limit * .04:
                echoes.extend((depth + f * (displayed_depth - depth), amplitude)
                              for f, amplitude in ((.25, 12), (.48, 8), (.73, 16)))
            noise_trace = []
            for i in range(241):
                station = depth_limit * i / 240
                amplitude = max(a * max(0, 1 - abs(station - d) / (depth_limit * .016))
                                for d, a in echoes)
                noise_trace.extend((x0 + i / 240 * (x1 - x0), y1 - amplitude / 100 * (y1 - y0)))
            canvas.create_line(*noise_trace, fill="#a6b7d5", width=1, tags=(*tags, "ascan_noise_example"))
        peak_x = x0 + max(0, min(depth, depth_limit)) / depth_limit * (x1 - x0)
        peak_y = y1 - .8 * (y1 - y0)
        shoulder = (x1 - x0) * .025
        canvas.create_line(x0, y1, max(x0, peak_x - shoulder), y1, peak_x, peak_y,
                           min(x1, peak_x + shoulder), y1, x1, y1,
                           fill="#facc55", width=2, tags=tags)
        canvas.create_oval(peak_x - 3, peak_y - 3, peak_x + 3, peak_y + 3,
                           fill="#facc55", outline="", tags=tags)
        canvas.create_text((x0 + x1) / 2, y1 + 24, anchor="n",
                           text=f"깊이 (mm) · {depth:.2f} mm / 가정 진폭 80%",
                           fill="#e2e8f0", tags=tags)
        if displayed_depth is not None:
            mixed_top, mixed_bottom = y1 + 75, y1 + 142
            mixed_x = x0 + displayed_depth / depth_limit * (x1 - x0)
            canvas.create_text(x0, mixed_top - 5, anchor="sw",
                               text=f"변환 귀환 예시 · 표시 깊이 {displayed_depth:.2f} mm",
                               fill="#a5f3fc", tags=tags)
            canvas.create_rectangle(x0, mixed_top, x1, mixed_bottom, outline="#2b425a", tags=tags)
            for fraction in (.25, .5, .75):
                px = x0 + fraction * (x1 - x0)
                canvas.create_line(px, mixed_top, px, mixed_bottom, fill="#2b425a", tags=tags)
            mixed_peak = mixed_bottom - .8 * (mixed_bottom - mixed_top)
            canvas.create_text(x0 - 5, mixed_peak, anchor="e", text="80", fill="#b9c9da", tags=tags)
            canvas.create_line(x0, mixed_bottom, mixed_x - shoulder, mixed_bottom, mixed_x, mixed_peak,
                               min(x1, mixed_x + shoulder), mixed_bottom, x1, mixed_bottom, fill="#67e8f9",
                               width=2, dash=(3, 2), tags=tags)
            canvas.create_text(left + 12, mixed_bottom + 8, anchor="nw",
                               text="같은 깊이 눈금 · 왕복 거리 동일 가정 · 예시 80%",
                               fill="#a5f3fc", tags=tags)
        if noise_example:
            canvas.create_text(left + 12, bottom - (30 if edit_measurement else 7), anchor="sw",
                               text="회색 파형: 조직 잡음 예시 · 임의 위치·진폭",
                               fill="#cbd5e1", tags=tags)
        if edit_measurement:
            canvas.create_text(left + 12, bottom - 8, anchor="sw", text="현재 위치·각도 지시 등록…", fill="#93c5fd",
                               tags=(*tags, "edit_measured_echo"))
            canvas.tag_bind("edit_measured_echo", "<Button-1>", lambda _event: edit_measurement())

    def draw(self, _event=None, *, report=False):
        pipe = self.piece_shape.get() == PIPE_SHAPE
        if not report:
            plan_title = "외면 전개도" if pipe else "평면도"
            if self.tabs.tab(self.plan, "text") != plan_title:
                self.tabs.tab(self.plan, text=plan_title)
            if self.piece_outline:
                self.thickness_slider.grid_remove()
                self.pipe_dimensions_label.grid_remove()
                self.outline_thickness_label.configure(
                    text=f"모재 최대 두께 (외곽선): {self.piece_outline.maximum_thickness:.2f} mm")
                editable = (self.piece_outline.butt_gap is not None and self.outline_draft is None
                            and not (self.piece_outline.manual_outer or self.piece_outline.manual_root))
                self.outline_thickness_button.state(["!disabled" if editable else "disabled"])
                self.outline_thickness_panel.grid()
            else:
                self.outline_thickness_panel.grid_remove()
                if pipe:
                    self.thickness_slider.grid_remove()
                    self.pipe_dimensions_label.configure(
                        text=f"외경 {self.pipe_od.get():.2f} mm · 벽 두께 {self.thickness.get():.2f} mm")
                    self.pipe_dimensions_label.grid()
                else:
                    self.pipe_dimensions_label.grid_remove()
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
        left_incline = self.piece_left_incline()
        tallest = max((probe[-2]["wedge_height"] for probe in self.probes), default=32)
        top = -max(tallest + 10 + max(0, incline, left_incline) * 85, incline * edge, left_incline * edge)
        bottom_depth = thickness + edge * max(0, -incline, -left_incline)
        t_geometry = self.current_t_section() if self.piece_shape.get() == T_SHAPE else None
        if t_geometry:
            top = min(top, min(y for polygon in t_geometry for _, y in polygon) - 10)
        if outline:
            envelope = filled_butt or outline
            top = min(y for _, y in envelope.top) - tallest - 10
            bottom_depth = max(y for _, y in envelope.bottom)
        index_dimensions = self.weld_index_dimensions()
        row_spacing = 24
        entry_probes = self.ut_entry_probes()
        dimension_rows = len(entry_probes)
        show_pa_entries = not report and self.show_pa_entries.get()
        show_pa_focus = not report and self.show_pa_focus.get()
        if show_pa_entries:
            dimension_rows += sum(kind in ("PA", "듀얼 PA") and enabled.get() and hardware["show_wedge"]
                                  and not hardware.get("side_mount")
                                  and self.probe_wave_matches(hardware)
                                  for _, enabled, _, _, kind, _, _, hardware, _ in self.visible_probes())
        reserve = 22 + dimension_rows * row_spacing if dimension_rows else 0
        entry_dimensions = []
        pa_entries = []
        weld_reference_marks = []
        ascan_indications = {}
        if not report:
            self.focus_law_previews.clear()
        ascan_gate_depths = {}
        ascan_measurement_contexts = {}

        def select_ascan_reference(probe_id, number, converted=False):
            self.ascan_reference_selection[probe_id] = (number, converted)
            self.angle_checks[probe_id] = self.angle_checks.pop(probe_id)
            self.show_virtual_ascan.set(True)
            self.draw()
            return "break"
        skip_labels = []
        scale = min(max(1, width - 32) / max(250, 2 * abs(left_x), 2 * abs(right_x)),
                    max(1, height - 64 - reserve) / (bottom_depth - top)) * (1 if report else self.view_zoom[canvas])
        center_y = (top + bottom_depth) / 2
        pan_x, pan_y = (0, 0) if report else self.view_pan[canvas]
        origin_x = width / 2 + pan_x
        origin_y = (height - reserve) / 2 - center_y * scale + pan_y
        self.annotation_views[canvas] = (origin_x, origin_y, scale, 1)

        def surface(x):
            return PlateOutline.height(outline.member_at(x).top, x) if outline else plate_surface(x, incline, left_incline)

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
            title = "파이프 축 방향 단면 · 원주 맞대기 용접 (mm)" if pipe else "단면 스케치 · 예시 빔 경로 (mm)"
            canvas.create_text(46, 35, anchor="nw", text=title, fill="#334155")
            notice = self.wedge_wave_notice()
            if notice:
                canvas.create_text(46, height - 10, anchor="sw", text=notice, fill="#9a3412", tags=("wedge_wave_notice",))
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
        elif t_geometry:
            draw_t_section(canvas, points, t_geometry)
        else:
            canvas.create_polygon(*points((-edge, surface(-edge)), (0, 0), (edge, surface(edge)),
                                         (edge, surface(edge) + thickness), (0, thickness),
                                         (-edge, surface(-edge) + thickness)),
                                  fill="#fff", outline="#475569")
            self.draw_weld(canvas, points, surface, thickness, self.weld, self.cap_overlaps)
        if not outline:
            dimension = "#27704b"
            station = -edge + min(6, edge / 3)
            depth = surface(station)
            canvas.create_line(*points((station, depth), (station, depth + thickness)), fill=dimension, arrow="both")
            canvas.create_text(*points((station + 4, depth + thickness / 2)), text=f"{thickness:.2f} mm",
                               anchor="w", fill=dimension)
        if self.direct_only:
            tiles, summary = self.direct_weld_reach()
            for polygon, reached in tiles:
                canvas.create_polygon(*points(*polygon), fill="#c3ead9" if reached else "#f9d1b6",
                                      outline="", tags=("direct_reach",))
            for bounds in self.direct_access:
                if isinstance(bounds, tuple):
                    low, high = max(left_x, bounds[0]), min(right_x, bounds[1])
                    if low < high:
                        canvas.create_line(*points((low, surface(low) - 2), (high, surface(high) - 2)),
                                           fill="#26665a", dash=(4, 3), arrow="both", tags=("direct_access",))
            if not report:
                guide = "직사빔 단면 도달도 · 초록 도달 / 주황 미도달 · 점선 접근 범위" if tiles else "직사빔"
                canvas.create_text(46, 55, anchor="nw", text=f"{guide}\n{summary[0]}", fill="#334155",
                                   tags=("direct_reach_legend",), justify="left")
                canvas.create_text(46, 90, anchor="nw", text="예상 빔 도달 상세…", fill="#1d4ed8",
                                   tags=("reach_details_link",))
                canvas.tag_bind("reach_details_link", "<Button-1>",
                                lambda _event: self.show_direct_reach_details(canvas, points))
        if not report:
            for probe_id, readout in self.angle_readouts.items():
                if probe_id in self.angle_checks:
                    readout.configure(text="상면 단면에 표시되는 빔이 없습니다.")
                    if not readout.winfo_manager():
                        readout.pack(anchor="w")
        for offset, enabled, color, direction, kind, label, scan_z, hardware, beamsets in self.visible_probes():
            if hardware.get("side_mount"):
                continue
            x = offset.get()
            def local(u, depth):
                world_x = x + direction * u
                return world_x, surface(world_x) + depth

            wedge = wedge_profile(hardware)
            conventional = kind == "일반 UT"
            selectable = (f"ut_select_{id(hardware)}",) if conventional else ()
            rays = []
            if hardware["show_wedge"]:
                if (enabled.get() or conventional) and self.probe_wave_matches(hardware):
                    rays = list(probe_rays(x, direction, kind, color, thickness, incline, edge,
                                           beamsets=beamsets, pitch=hardware["pitch"], element_count=hardware["elements"],
                                           wedge_speed=hardware["velocity"], part_speed=self.beam_speed(hardware),
                                           reverse_elements=hardware["reverse_elements"], wedge=wedge,
                                           caps=self.ray_caps(), outline=filled_butt or outline, left_incline=left_incline,
                                           direct_only=self.direct_only))
                if not conventional:
                    canvas.create_polygon(*points(*(local(*point) for point in wedge.outline())),
                                          fill="#a9a5de", outline="#343454", tags=("wedge_body",))
                self.draw_probe_mount(canvas, points, local, wedge, hardware,
                                      self.probe_display_label(kind, label, hardware, beamsets), selectable,
                                      conventional=conventional,
                                      entry_u=(rays[0][1][1][0] - x) * direction if conventional and rays else None)
                if id(hardware) in entry_probes and rays:
                    entry_dimensions.append((id(hardware), rays[0][1][1], color,
                                             self.probe_display_label(kind, label, hardware, beamsets),
                                             not report and id(hardware) == self.selected_ut))
            if kind != "일반 UT" and hardware["show_wedge"] and self.editing_beamset and self.editing_beamset[0] is beamsets:
                index = self.editing_beamset[1]
                selected_order = element_order(beamsets[index], hardware["reverse_elements"]) if index < len(beamsets) else hardware["reverse_elements"]
                low, high = (hardware["elements"], 1) if selected_order else (1, hardware["elements"])
                for fraction, number in ((0, low), (1, high)):
                    u, depth = wedge.transducer_point(fraction, hardware["pitch"], hardware["elements"])
                    canvas.create_text(*points(local(u, depth - 7)), text=str(number), fill="#18283c")
            if enabled.get() and hardware["show_wedge"]:
                active = self.editing_beamset
                checked_angle = (self.angle_checks.get(id(hardware))
                                 if not report and not (active and active[0] is beamsets) else None)
                focused_ray = None
                if checked_angle is not None:
                    index, angle = checked_angle
                    focused_ray = next((path for _, path in rays if isinstance(path, PaRayPath)
                                        and path.beamset_index == index and isclose(path.angle, angle)), None)
                    readout = self.angle_readouts[id(hardware)]
                    if focused_ray is None:
                        readout.configure(text=f"{angle:g}° · 시험체에 입사하는 빔 없음")
                    else:
                        entry, end = focused_ray[1:3]
                        end_label = {"bottom": "저면", "top": "상면", "side": "측면"}[focused_ray.first_face]
                        distance = hypot(end[0] - entry[0], end[1] - entry[1])
                        fusion_text = "직접 그린 외곽선은 기준점 계산 미지원"
                        if outline or t_geometry:
                            reference_rows = []
                        else:
                            hits = fusion_line_hits(entry, end, surface, thickness, self.weld)
                            first_side, first_hit = next(iter(hits.items()), (None, None))
                            near, far = ("좌측", "우측") if direction > 0 else ("우측", "좌측")
                            reference_rows = (("①", f"입사측 개선면 ({near})", hits.get(near), first_side == near),
                                              ("②", "용접부 중심선", weld_center_hit(entry, end, surface, thickness), False),
                                              ("③", f"반대쪽 개선면 ({far})", hits.get(far), first_side == far))
                        if reference_rows:
                            lines = ["직사빔 비교 기준 (mm)"]
                            ascan_references = []
                            for number, name, point, first in reference_rows:
                                if point is None:
                                    lines.append(f"{number} {name} · 직사 미도달")
                                    continue
                                px, py = point
                                depth = py - surface(px)
                                mixed_depth = (mixed_return_display_depth(depth, self.compression.get(), self.shear.get())
                                               if number != "②" and self.probe_uses_longitudinal_wave(hardware) else None)
                                ascan_references.append((number, depth, mixed_depth))
                                sound_path = hypot(px - entry[0], py - entry[1])
                                lines.append(f"{number} {name}" + (" ◇" if first else ""))
                                lines.append(f"   X {px:+.2f} · 깊이 Y {depth:.2f}")
                                lines.append(f"   편도 음로 {sound_path:.2f}")
                                weld_reference_marks.append((id(hardware), point, number, first))
                            if first_hit is not None:
                                lines.append("◇ 첫 융합선 교차 · 모드 변환 가능")
                            ascan_indications[id(hardware)] = (label, angle, thickness, ascan_references)
                            if not incline and not left_incline and end[1] > entry[1]:
                                depth_per_mm = (end[1] - entry[1]) / distance
                                ascan_gate_depths[id(hardware)] = [
                                    (start * depth_per_mm, min(stop, distance) * depth_per_mm, color)
                                    for start, stop, color in pa_gate_ranges(beamsets[index]) if start < distance
                                ]
                            if not incline and not left_incline and thickness > 0 and end[1] > entry[1]:
                                specimen = (self.piece_shape.get(), edge, thickness, self.material.get(),
                                            self.compression.get(), self.shear.get(), tuple(self.weld))
                                key = (specimen, offset.get(), scan_z.get(), direction, index, angle, entry, end,
                                       repr(beamsets[index]), hardware["wedge_part"], self.probe_uses_longitudinal_wave(hardware))
                                ascan_measurement_contexts[id(hardware)] = (key, entry, end, direction,
                                                                            scan_z.get(), specimen)
                            fusion_text = "\n".join(lines)
                        readout.configure(text=f"입사 X {entry[0]:+.2f} mm\n{end_label} X {end[0]:+.2f} mm"
                                               f" · 편도 음로 {distance:.2f} mm\n{fusion_text}")
                        beamset = beamsets[index]
                        if beamset.focus_length > 0 and hardware["transducer_part"] != A27_DMA_PROBE:
                            law = []
                            flat_top = not outline and not incline and not left_incline
                            focus_distance = pa_focus_distance(focused_ray, beamset, flat_top)
                            if (flat_top and beamset.use_refraction and wedge.first_element_x is not None
                                    and focus_distance is not None and focus_distance < distance):
                                focus = pa_sound_path_interval(focused_ray[:3], focus_distance, focus_distance)
                                count = hardware["elements"]
                                reverse = element_order(beamset, hardware["reverse_elements"])
                                sources = []
                                for number in range(beamset.first_element, beamset.first_element + beamset.aperture):
                                    element = count - number if reverse else number - 1
                                    u, y = wedge.element_point(element, hardware["pitch"])
                                    sources.append((offset.get() + direction * u, entry[1] + y))
                                contact = sorted(offset.get() + direction * u for u in (wedge.rear, WEDGE_FRONT))
                                contact = (max(-edge, contact[0]), min(edge, contact[1]))
                                if focus:
                                    law = pa_flat_focus_law(sources, focus[0], entry[1], contact,
                                                            hardware["velocity"], self.beam_speed(hardware))
                            if law:
                                max_delay = max(delay for *_, delay in law)
                                focus_info = f"집속 송신 지연 0~{max_delay:.3f} µs · {len(law)}소자"
                                self.focus_law_previews[id(hardware)] = [
                                    (index + 1, f"{angle:.6f}", number,
                                     *(f"{value:.6f}" for value in (*source, *crossing, *target, delay)))
                                    for number, (source, crossing, target, delay) in
                                    enumerate(law, beamset.first_element)
                                ]
                            elif focus_distance is None:
                                focus_info = "초점 미도달 · 평판과 선택한 초점 기준의 깊이를 확인하세요."
                            elif focus_distance >= distance:
                                focus_info = "반사 구간 초점 표시 · 송신 지연 산출은 직사 구간에서 지원"
                            else:
                                focus_info = "집속 지연 산출 불가 · 평판, 소자 좌표 및 직사 음로 확인"
                            readout.configure(text=readout.cget("text") + "\n" + focus_info)
                if show_pa_entries and kind in ("PA", "듀얼 PA") and rays:
                    active = self.editing_beamset
                    if checked_angle is not None:
                        entry_color = beamset_color(checked_angle[0], color)
                        entries = [focused_ray[1]] if focused_ray is not None else []
                        angles = {checked_angle[1]}
                    elif active and active[0] is beamsets and active[1] < len(beamsets):
                        displayed_sets = [beamsets[active[1]]]
                        entry_color = beamset_color(active[1], color)
                        entries = [path[1] for _, path in rays if path.beamset_index == active[1]]
                        angles = set(displayed_sets[0].angles())
                    else:
                        entry_color = color
                        entries = [path[1] for _, path in rays]
                        angles = {angle for beamset in beamsets for angle in beamset.angles()}
                    if entries:
                        left = min(entries, key=lambda point: point[0])
                        right = max(entries, key=lambda point: point[0])
                        pa_entries.append((left, right, entry_color, label, angles))
                for beam_color, path in rays:
                    active = self.editing_beamset
                    tags = ()
                    if active:
                        selected = (active[0] is beamsets and
                                    (path.beamset_index == active[1] if isinstance(path, PaRayPath)
                                     else beam_color == beamset_color(active[1], color)))
                        if selected:
                            tags = ("active_beam",)
                        else:
                            beam_color = "#aebaca"
                    elif checked_angle is not None:
                        if path is focused_ray:
                            tags = ("active_beam",)
                        else:
                            beam_color = "#aebaca"
                    displayed_path = path
                    if isinstance(path, PaRayPath):
                        displayed_path = pa_display_path(path, beamsets[path.beamset_index], self.beam_speed(hardware))
                    canvas.create_line(*points(*displayed_path), fill=beam_color, width=2 if path is focused_ray else 1,
                                       tags=(*tags, "section_beam"))
                    preview_focus = (active and active[0] is beamsets and isinstance(path, PaRayPath)
                                     and path.beamset_index == active[1])
                    saved_focus = (show_pa_focus and not active and checked_angle is None
                                   and isinstance(path, PaRayPath)
                                   and beamsets[path.beamset_index].focus_length > 0)
                    if path is focused_ray:
                        for start, stop, gate_color in pa_gate_ranges(beamsets[path.beamset_index]):
                            gate = pa_sound_path_interval(displayed_path, start, stop)
                            if len(gate) > 1:
                                canvas.create_line(*points(*gate), fill=gate_color, width=4,
                                                   tags=(*tags, "section_beam"))
                    if preview_focus or saved_focus or (show_pa_focus and path is focused_ray):
                        beamset = beamsets[path.beamset_index]
                        focus_distance = pa_focus_distance(path, beamset, not outline and not incline and not left_incline)
                        if focus_distance is not None:
                            focus = pa_sound_path_interval(displayed_path, focus_distance, focus_distance)
                            if focus:
                                fx, fy = points(focus[0])
                                canvas.create_oval(fx - 4, fy - 4, fx + 4, fy + 4, fill="#ffe270",
                                                   outline="#674500", tags=(*tags, "section_beam", "focus_point"))
                    if conventional:
                        entry_x, entry_y = points(path[1])
                        canvas.create_polygon(entry_x - 4, entry_y - 7, entry_x + 4, entry_y - 7,
                                              entry_x, entry_y, fill="#fff", outline=beam_color,
                                              tags=("mwb_entry", *selectable))
                        canvas.create_oval(entry_x - 2.5, entry_y - 2.5, entry_x + 2.5, entry_y + 2.5,
                                           fill=beam_color, outline="#fff", tags=("mwb_entry", *selectable))
                        for point, stage in path.skip_marks:
                            mx, my = points(point)
                            canvas.create_oval(mx - 2, my - 2, mx + 2, my + 2, fill=beam_color, outline="",
                                               tags=("ut_skip_mark",))
                            skip_labels.append((mx, my, stage, beam_color))
                    if tags:
                        entry_x, entry_y = points(path[1])
                        canvas.create_oval(entry_x - 2, entry_y - 2, entry_x + 2, entry_y + 2,
                                           fill=beam_color, outline="", tags=("active_entry",))

        canvas.tag_raise("active_beam")
        canvas.tag_raise("active_entry")
        canvas.tag_raise("mwb_entry")
        canvas.tag_raise("ut_skip_mark")
        canvas.tag_raise("focus_point")
        canvas.tag_raise("haz_label")
        ascan_probe = next((key for key in reversed(self.angle_checks) if key in ascan_indications), None)
        ascan_number = None
        ascan_converted = False
        if ascan_probe is not None:
            choices = ascan_indications[ascan_probe][-1]
            saved_number, saved_converted = self.ascan_reference_selection.get(ascan_probe, (None, False))
            if choices:
                ascan_number = next((number for number, _, _ in choices if number == saved_number), choices[0][0])
                ascan_converted = saved_converted and any(number == ascan_number == saved_number and mixed is not None
                                                          for number, _, mixed in choices)
        for probe_id, point, number, first in weld_reference_marks:
            x, y = points(point)
            marker = f"ascan_ref_{probe_id}_{number}"
            selected = self.show_virtual_ascan.get() and (probe_id, number) == (ascan_probe, ascan_number)
            if first:
                canvas.create_polygon(x, y - 5, x + 5, y, x, y + 5, x - 5, y,
                                      fill="#facc55" if selected else "#fef3c7", outline="#92400e", width=2,
                                      tags=("fusion_line_hit", marker))
            else:
                canvas.create_oval(x - 3, y - 3, x + 3, y + 3, fill="#facc55" if selected else "#fff",
                                   outline="#4338ca", width=2, tags=("weld_reference_mark", marker))
            offsets = {"①": (-10, -10, "se"), "②": (0, -12, "s"), "③": (10, -10, "sw")}
            dx, dy, anchor = offsets[number]
            canvas.create_text(x + dx, y + dy, text=number, anchor=anchor, fill="#312e81",
                               tags=("weld_reference_mark", marker))
            canvas.tag_bind(marker, "<Button-1>", lambda _event, key=probe_id, n=number: select_ascan_reference(key, n))

        if not report and self.manual_cap_draft is not None:
            _, vertices = self.manual_cap_draft
            if len(vertices) >= 2:
                canvas.create_line(*points(*PlateOutline.smooth_cap(vertices)), fill="#9a3412", width=2, dash=(4, 3))
            for vertex in vertices:
                px, py = points(vertex)
                canvas.create_oval(px - 3, py - 3, px + 3, py + 3, fill="#9a3412", outline="")

        index_rows = {-1: 0, 1: 0}
        index_label_boxes = []
        index_center = self.t_dimensions[2] if t_geometry else 0
        for front, color, _ in index_dimensions:
            front_x, front_y = points((front, surface(front)))
            center_x, center_y = points((index_center, surface(index_center)))
            side = -1 if front < index_center else 1
            y = min(front_y, center_y) - 28 - index_rows[side] * row_spacing
            index_rows[side] += 1
            label_x = (center_x + front_x) / 2
            label_id = canvas.create_text(label_x, y - 2, anchor="s", fill=color,
                                          text=f"{abs(front - index_center):.2f} mm",
                                          tags=("probe_index", "probe_index_label"))
            x0, y0, x1, y1 = canvas.bbox(label_id)
            while any(x0 - 4 < right and x1 + 4 > left and y0 - 2 < bottom and y1 + 2 > top
                      for left, top, right, bottom in index_label_boxes):
                step = max(row_spacing, y1 - y0 + 4)
                y -= step
                y0 -= step
                y1 -= step
            canvas.coords(label_id, label_x, y - 2)
            index_label_boxes.append((x0, y0, x1, y1))
            canvas.create_line(front_x, front_y, front_x, y - 3, fill=color, dash=(2, 3), tags=("probe_index",))
            canvas.create_line(center_x, center_y, center_x, y - 3, fill="#64748b", dash=(2, 3), tags=("probe_index",))
            canvas.create_line(center_x, y, front_x, y, fill=color, arrow="both", tags=("probe_index",))
        canvas.tag_raise("probe_index_label")

        for row, (_, entry, color, label, selected) in enumerate(entry_dimensions):
            entry_x, entry_y = points(entry)
            center_x, plate_y = points((0, bottom_depth if outline else thickness))
            y = plate_y + 24 + row * row_spacing
            tags = ("ut_entry_distance", "selected_ut_entry") if selected else ("ut_entry_distance",)
            canvas.create_line(entry_x, entry_y, entry_x, y + 2, fill=color, dash=(2, 3), tags=tags)
            canvas.create_line(center_x, plate_y, center_x, y + 2, fill="#64748b", dash=(2, 3), tags=tags)
            canvas.create_line(center_x, y, entry_x, y, fill=color, arrow="both", width=2 if selected else 1, tags=tags)
            canvas.create_text((center_x + entry_x) / 2, y - 2, anchor="s", fill=color,
                               text=f"{label} · 입사점 거리 Y {abs(entry[0]):.2f} mm", tags=tags)

        for row, (left, right, color, label, angles) in enumerate(
                pa_entries, start=len(entry_dimensions)):
            single_entry = isclose(left[0], right[0], abs_tol=.005)
            angle_text = f" {next(iter(angles)):g}°" if len(angles) == 1 else ""
            value = f"{left[0]:+.2f}" if single_entry else f"{left[0]:+.2f} ~ {right[0]:+.2f}"
            _, plate_y = points((0, bottom_depth))
            y = plate_y + 24 + row * row_spacing
            for entry in (left,) if single_entry else (left, right):
                px, py = points(entry)
                canvas.create_line(px, py, px, y, fill=color, dash=(2, 3), tags=("pa_entry",))
                canvas.create_oval(px - 4, py - 4, px + 4, py + 4, fill="#fff", outline=color,
                                   width=2, tags=("pa_entry",))
            left_px, _ = points(left)
            right_px, _ = points(right)
            if not single_entry:
                canvas.create_line(left_px, y, right_px, y, fill=color, tags=("pa_entry",))
            canvas.create_text((left_px + right_px) / 2, y + 2, anchor="n", fill=color,
                               text=f"{label}{angle_text} · 입사 X {value} mm", tags=("pa_entry",))

        offset = self.index_offset.get()
        if offset:
            bottom = surface(offset) + thickness
            canvas.create_line(*points((offset, bottom - 7), (offset, bottom + 5)), fill="#475569", dash=(3, 2))
            canvas.create_text(*points((offset, bottom + 7)), text=f"인덱스 {offset:+.2f} mm", anchor="n", fill="#334155",
                               tags=("piece_index",))
        self.render_annotations(canvas)
        for mx, my, stage, color in skip_labels:
            # Prefer the plate side of each reflection so the exterior dimension rows stay clear.
            vertical = -1 if stage == 0.5 else 1
            label = canvas.create_text(mx, my, text=f"{stage:g}스킵", fill=color, tags=("ut_skip_mark",))
            for dy in (vertical * 5, vertical * 19, -vertical * 5, -vertical * 19):
                for dx in (7, -7):
                    anchor = ("n" if dy > 0 else "s") + ("w" if dx > 0 else "e")
                    canvas.coords(label, mx + dx, my + dy)
                    canvas.itemconfigure(label, anchor=anchor)
                    x1, y1, x2, y2 = canvas.bbox(label)
                    if (36 <= x1 and 27 <= y1 and x2 <= width and y2 <= height
                            and not any(item != label and canvas.type(item) == "text"
                                        for item in canvas.find_overlapping(x1 - 2, y1 - 2, x2 + 2, y2 + 2))):
                        break
                else:
                    continue
                break
            else:
                canvas.delete(label)
        if not report:
            self.draw_rulers(canvas)
            if self.show_virtual_ascan.get() and ascan_probe is not None:
                context = ascan_measurement_contexts.get(ascan_probe)
                measurement = self.measured_echoes.get((ascan_probe, context[0])) if context else None
                if context:
                    records = measured_echo_section(self.measured_echoes, context[-1], context[-2])
                    self.draw_measured_echo_locations(canvas, points, width, height, records, measurement)
                self.draw_virtual_ascan(canvas, width, height, *ascan_indications[ascan_probe], ascan_number,
                                        select_reference=lambda number, converted=False: select_ascan_reference(
                                            ascan_probe, number, converted),
                                        noise_example=self.show_ascan_noise_example.get(),
                                        edit_measurement=(lambda: self.edit_measured_echo(ascan_probe, context))
                                        if context else None, measurement=measurement,
                                        converted_selected=ascan_converted,
                                        gate_depths=ascan_gate_depths.get(ascan_probe, ()))
        return {probe_id: abs(entry[0]) for probe_id, entry, *_ in entry_dimensions}


if __name__ == "__main__":
    window = tk.Tk()
    Viewer(window)
    try:
        window.mainloop()
    except KeyboardInterrupt:
        window.destroy()
