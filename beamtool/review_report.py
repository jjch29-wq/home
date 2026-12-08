"""Printable, standalone PAUT review sheets generated from the workbench."""

from html import escape
from math import hypot


REPORT_LANGUAGES = ("한국어", "English", "한·영 병기")
REPORT_FIELDS = (
    ("language", "출력 언어"),
    ("project", "프로젝트 / 용접부 ID"),
    ("exam_volume", "요구 검사 범위 / 근거"),
    ("remarks", "검토 메모"),
)
INSTRUMENT_FIELDS = (
    ("instrument", "장비 / 모델"),
    ("setup", "설정 파일 / 절차서"),
    ("sampling", "샘플링 / 포인트 / 압축"),
    ("dynamic_range", "동적 범위 / 사양 출처"),
    ("pulser", "펄서 전압 / 펄스 폭"),
    ("gain", "수신 게인 / 필터"),
    ("acquisition", "취득률 / PRF"),
    ("focus", "초점 / 게이트"),
)
INSTRUMENT_LABELS_EN = {
    "instrument": "Instrument / model", "setup": "Setup file / procedure",
    "sampling": "Sampling / points / compression", "dynamic_range": "Dynamic range / source",
    "pulser": "Pulser voltage / width", "gain": "Gain / filter",
    "acquisition": "Acquisition rate / PRF", "focus": "Focus / gates",
}


def report_label(language, ko, en):
    if language == "English":
        return en
    if language == "한·영 병기":
        return f"{ko} / {en}"
    return ko


def review_kind(probe_kinds, metadata):
    kinds = set(probe_kinds)
    if kinds == {"일반 UT"} or (not kinds and metadata.get("instrument_type") == "UT"):
        return "UT"
    return "UT·PAUT" if "일반 UT" in kinds else "PAUT"


def section_svg(canvas, language="한국어", inspection="PAUT"):
    items = [(item, canvas.bbox(item)) for item in canvas.find_all()
             if canvas.type(item) in ("line", "polygon", "rectangle", "oval", "text")]
    items = [(item, bounds) for item, bounds in items if bounds]
    if not items:
        raise ValueError("출력할 단면이 없습니다.")

    def numbers(values):
        return " ".join(f"{value:.3f}" for value in values)

    bounds = (min(box[0] for _, box in items) - 12, min(box[1] for _, box in items) - 12,
              max(box[2] for _, box in items) + 12, max(box[3] for _, box in items) + 12)
    x1, y1, x2, y2 = bounds
    svg_label = escape(report_label(language, f"{inspection} 단면 스케치", f"{inspection} cross-section"), quote=True)
    fragments = [f'<svg xmlns="http://www.w3.org/2000/svg" role="img" aria-label="{svg_label}" '
                 f'viewBox="{numbers((x1, y1, x2 - x1, y2 - y1))}">']

    def style(item, color, fallback="none"):
        value = canvas.itemcget(item, color)
        if not value:
            return fallback
        r, g, b = canvas.winfo_rgb(value)
        return f"#{r // 257:02x}{g // 257:02x}{b // 257:02x}"

    for item, (left, top, right, bottom) in items:
        shape = canvas.type(item)
        coords = canvas.coords(item)
        fill = style(item, "fill")
        if shape == "text":
            text = canvas.itemcget(item, "text")
            tags = set(canvas.gettags(item))
            if tags & {"probe_index", "wedge_distance", "piece_index"}:
                for ko, en in (("용접 중심–웨지 앞", "Weld center to wedge front"),
                               ("Y=0–웨지 앞", "Y=0 to wedge front"), ("인덱스", "Index")):
                    text = text.replace(ko, report_label(language, ko, en))
            if "ut_entry_distance" in tags:
                text = text.replace("입사점 거리 Y", report_label(language, "입사점 거리 Y", "Entry distance Y"))
            if "ut_skip_mark" in tags:
                text = text.replace("스킵", report_label(language, "스킵", " skip"))
            text = escape(text)
            fragments.append(
                f'<text x="{(left + right) / 2:.2f}" y="{(top + bottom) / 2:.2f}" '
                f'fill="{fill}" font-size="{max(10, min(19, (bottom - top) * .8)):.2f}" '
                f'text-anchor="middle" dominant-baseline="central">{text}</text>')
            continue
        stroke = fill if shape == "line" else style(item, "outline")
        dash = canvas.itemcget(item, "dash")
        dash_style = f' stroke-dasharray="{escape(dash, quote=True)}"' if dash else ""
        pen = f'stroke="{stroke}" stroke-width="{float(canvas.itemcget(item, "width")):.2f}"{dash_style}'
        if shape in ("line", "polygon"):
            element = "polyline" if shape == "line" else "polygon"
            fragments.append(f'<{element} points="{numbers(coords)}" fill="{fill if shape == "polygon" else "none"}" {pen}/>')
            if shape == "line":
                arrow = canvas.itemcget(item, "arrow")
                for side in ("first", "last"):
                    if arrow not in (side, "both"):
                        continue
                    x, y, a, b = coords[:4] if side == "first" else (*coords[-2:], *coords[-4:-2])
                    size = hypot(a - x, b - y)
                    if size > 0:
                        ux, uy = (a - x) / size, (b - y) / size
                        tip = (x, y, x + 7 * ux - 3 * uy, y + 7 * uy + 3 * ux,
                               x + 7 * ux + 3 * uy, y + 7 * uy - 3 * ux)
                        fragments.append(f'<polygon points="{numbers(tip)}" fill="{stroke}"/>')
            continue
        a, b, c, d = coords
        if shape == "rectangle":
            fragments.append(f'<rect x="{min(a, c):.3f}" y="{min(b, d):.3f}" width="{abs(c-a):.3f}" '
                             f'height="{abs(d-b):.3f}" fill="{fill}" {pen}/>')
        else:
            fragments.append(f'<ellipse cx="{(a+c)/2:.3f}" cy="{(b+d)/2:.3f}" rx="{abs(c-a)/2:.3f}" '
                             f'ry="{abs(d-b)/2:.3f}" fill="{fill}" {pen}/>')
    fragments.append("</svg>")
    return "".join(fragments)


def render_review_sheet(data, metadata, diagram, *, ut_entries=None, ut_scan=None, direct_reach=None,
                        longitudinal_wave=False, wave_mismatches=()):
    piece = data["piece"]
    direct_only = piece.get("direct_only", False)
    outline = piece["outline"]
    language = metadata.get("language", REPORT_LANGUAGES[0])
    inspection = review_kind((probe["kind"] for probe in data["probes"]), metadata)
    ut_entries = ut_entries or {}

    def tr(ko, en):
        return report_label(language, ko, en)

    def fmt(value):
        return f"{value:.4f}".rstrip("0").rstrip(".")

    def cell(value):
        return escape(str(value))

    def pairs(rows):
        return "<table class='pairs'><tbody>" + "".join(
            f"<tr><th scope='row'>{cell(label)}</th><td>{cell(value)}</td></tr>"
            for label, value in rows) + "</tbody></table>"

    def table(headers, rows):
        headings = "".join(f"<th scope='col'>{cell(value)}</th>" for value in headers)
        contents = "".join("<tr>" + "".join(f"<td>{cell(value)}</td>" for value in row) + "</tr>" for row in rows)
        if not contents:
            contents = f'<tr><td colspan="{len(headers)}">{tr("등록된 설정 없음", "No settings recorded")}</td></tr>'
        return f"<table><thead><tr>{headings}</tr></thead><tbody>{contents}</tbody></table>"

    def field(key):
        return metadata.get(key, "").strip() or tr("미확인", "Unconfirmed")

    rows = []
    ut_rows = []
    ranges = []
    increments = set()
    for probe_index, probe in enumerate(data["probes"]):
        hardware = probe["hardware"]
        mount = hardware.get("side_mount")
        position = (f"{tr('측면', 'Side')} Y {fmt(-mount['depth'])}" if mount else
                    f"{tr('상면', 'Top')} X {fmt(probe['position'] + (9 if probe['position'] < 0 else -9))}")
        visible = hardware["show_wedge"] and probe["enabled"]
        beam_status = (tr("웨지 파형 확인 필요", "Check wedge wave mode") if probe_index in wave_mismatches else
                       tr("표시", "Shown") if visible else tr("숨김", "Hidden"))
        element_layout = f'{hardware["elements"]} / {fmt(hardware["pitch"])}'
        if hardware["transducer_part"] == "4DM16X2SM-16X6-A27":
            element_layout += " · Tx/Rx 16×2"
            beam_status += " · " + tr("종파 단면 근사", "Approximate longitudinal section")
        probe_name = probe["label"]
        for ko, en in (("듀얼 PA", "Dual PA"), ("일반 UT", "Conventional UT"), ("송신", "Tx"), ("수신", "Rx")):
            probe_name = probe_name.replace(ko, tr(ko, en))
        if probe["kind"] == "일반 UT":
            beam = next(iter(probe["beamsets"]), None)
            entry = ut_entries.get(probe_index)
            unconfirmed = tr("미확인", "Unconfirmed")
            model = hardware["transducer_part"].strip()
            model_upper = model.upper()
            manufacturer = hardware.get("manufacturer", "").strip()
            if not manufacturer:
                manufacturer = "Krautkrämer" if model_upper.startswith("MWB") else "TKS" if model_upper.startswith("TKS") else unconfirmed
            ut_rows.append((manufacturer, model or unconfirmed,
                            hardware.get("serial_number") or unconfirmed,
                            f'{fmt(beam["start"])}°' if beam else unconfirmed,
                            tr("직사빔", "Direct") if direct_only else fmt(beam.get("ut_skip", 1)) if beam else unconfirmed,
                            f"{entry:.2f} mm" if entry is not None else unconfirmed,
                            beam_status))
            continue
        for index, beamset in enumerate(probe["beamsets"] or [None], 1):
            if beamset:
                first, last, step = (beamset[key] for key in ("start", "stop", "step"))
                count = int((last - first) / step + 1e-9) + 1
                ranges.append((first, first + (count - 1) * step))
                increments.add(step)
                aperture_basis = "N×피치" if language == "한국어" else "N×pitch"
                aperture = (f'{beamset["first_element"]} / {beamset["aperture"]}\n'
                            f'{fmt(beamset["aperture"] * hardware["pitch"])} mm ({aperture_basis})')
                angle = f"{fmt(first)}-{fmt(first + (count - 1) * step)}°"
                detail = f"{angle} / {count}"
                name = f'{probe_name} · {index}'
            else:
                aperture, detail, name = "-", tr("스윕 미설정", "Sweep not set"), probe_name
            rows.append((name, hardware["transducer_part"] or tr("미지정", "Not set"),
                         hardware["wedge_part"] or tr("미지정", "Not set"),
                         fmt(hardware["frequency"]), element_layout,
                         aperture, detail, f'{position} · Z {fmt(probe["scan_z"])}',
                         beam_status))
    sweep = f"{fmt(min(a for a, _ in ranges))}-{fmt(max(b for _, b in ranges))}°" if ranges else "-"
    step = f"{fmt(next(iter(increments)))}°" if len(increments) == 1 else (tr("빔셋별 상이", "Varies by beamset") if increments else "-")
    dimensions = f'{fmt(piece["piece_length"])} × {fmt(piece["piece_width"])} × {fmt(piece["thickness"])} mm'
    if outline:
        span = outline["top"][-1][0] - outline["top"][0][0]
        dimensions = f'X {fmt(span)} mm · {tr("폭", "Width")} {fmt(piece["piece_width"])} mm · {tr("두께는 외곽선 참조", "Thickness per outline")}'
    shape = piece["piece_shape"]
    if shape == "파이프":
        diameter = piece["pipe_od"]
        wall = piece["thickness"]
        dimensions = (f'OD {fmt(diameter)} mm · ID {fmt(diameter - 2 * wall)} mm · '
                      f'{tr("벽 두께", "Wall thickness")} {fmt(wall)} mm · '
                      f'{tr("축 방향 길이", "Axial length")} {fmt(piece["piece_length"])} mm')
    shape_name = tr(shape, {"평판": "Flat plate", "경사 단면": "Sloped section", "사용자 지정": "Custom",
                          "파이프": "Pipe", "T형": "T-joint",
                            "직접 그린 외곽선": "Drawn outline"}.get(shape, shape))
    velocity_label = (tr("재질 / 종파 음속", "Material / longitudinal velocity") if longitudinal_wave else
                      tr("재질 / 횡파 음속", "Material / shear velocity"))
    velocity = piece["compression" if longitudinal_wave else "shear"]
    basic_rows = [(tr("형상 / 치수", "Geometry / dimensions"), f'{shape_name} · {dimensions}'),
                  (velocity_label, f'{piece["material"]} · {fmt(velocity)} mm/µs')]
    if not longitudinal_wave and any(
        probe["hardware"]["transducer_part"] == "4DM16X2SM-16X6-A27"
        and probe["hardware"]["wedge_part"] in ("SA27-DNCR-IHC DMA", "SA27-DN55L-FD15-IHC DMA")
        for probe in data["probes"]
    ):
        basic_rows.append((tr("A27 종파 음속", "A27 longitudinal velocity"), f'{fmt(piece["compression"])} mm/µs'))
    if shape == "사용자 지정":
        left, right = piece.get("left_slope_angle", 0), piece["custom_slope_angle"]
        basic_rows.append((tr("판 경사각", "Plate slopes"),
                           f'{tr("왼쪽", "Left")} {fmt(left)}° · {tr("오른쪽", "Right")} {fmt(right)}°'))
    if inspection != "UT":
        basic_rows.append((tr("굴절각 범위 / 간격", "Sweep / step"), f"{sweep} / {step}"))
    weld_detail = f'{tr("베벨", "Bevel")} {fmt(data["weld"][1])}° · {tr("루트 간격", "Root gap")} {fmt(data["weld"][3])} mm'
    if shape == "파이프":
        weld_detail = f'{tr("원주 맞대기 · 축 방향 단면", "Circumferential butt weld · axial section")} · {weld_detail}'
    elif shape == "T형":
        upright, height, center, gap, lh, la, lc, rh, ra, rc = piece["t_dimensions"]
        basic_rows.append((tr("수직판", "Upright plate"),
                           f'{fmt(upright)} × {fmt(height)} mm · X {fmt(center)} mm · 90°'))
        details = [f'{tr("루트 간격", "Root gap")} {fmt(gap)} mm']
        if piece.get("t_full_penetration", False):
            details.insert(0, tr("완전용입 형상", "Full penetration (schematic)"))
        if lh > 0 and la > 0 and rh > 0 and ra > 0:
            details.insert(0, tr("V 개선 · 양측", "Double bevel"))
        elif (lh > 0 and la > 0) or (rh > 0 and ra > 0):
            details.insert(0, tr("일면 개선", "Single bevel"))
        for label, h, angle, cap in ((tr("왼쪽", "Left"), lh, la, lc), (tr("오른쪽", "Right"), rh, ra, rc)):
            if h or angle:
                details.append(f'{label} {fmt(h)} mm / {fmt(90 - angle)}° '
                               f'{tr("(수평 기준)", "(from horizontal)")}')
            elif cap:
                details.append(f'{tr("백 덧살", "Back reinforcement")} · {label} {fmt(cap)} mm')
        weld_detail = " · ".join(details)
    basic_rows.append((tr("용접부", "Weld"), tr("외곽선 참조", "See drawn outline") if outline else weld_detail))
    basic = pairs(basic_rows)
    def instrument_value(key):
        value = field(key)
        if metadata.get(f"instrument_ref_{key}") == metadata.get(key) and metadata.get(key):
            return f"{value} · {tr('제조사 참고', 'Manufacturer reference')}"
        return value

    conventional = metadata.get("instrument_type", inspection) == "UT"
    settings = pairs(
        (tr("게이트", "Gate") if conventional and key == "focus" else tr(label, INSTRUMENT_LABELS_EN[key]),
         instrument_value(key))
        for key, label in INSTRUMENT_FIELDS
        if not conventional or key not in ("sampling", "dynamic_range")
    )
    coverage_rows = [(tr("요구 검사 범위 / 근거", "Examination volume / basis"), field("exam_volume"))]
    if direct_only:
        wave = tr("종파", "Longitudinal") if longitudinal_wave else tr("횡파", "Shear")
        access = []
        for side, bounds in zip((tr("좌측", "Left"), tr("우측", "Right")), piece["direct_access"]):
            if bounds == "blocked":
                value = tr("접근 불가", "Inaccessible")
            elif bounds is None:
                value = tr("자동 범위", "Automatic range")
            else:
                value = f"{bounds[0]:g} ~ {bounds[1]:g} mm"
            access.append(f"{side} {value}")
        coverage_rows.append((tr("계획 주사 범위", "Planned scan range"),
                              f'{tr("직사빔", "Direct beam")} · {wave} · {tr("웨지 앞 X", "Wedge front X")} · {" / ".join(access)}'))
        if direct_reach:
            coverage_rows.append((tr("단면 기하학적 도달", "Geometric section reach"), tr(*direct_reach)))
            coverage_rows.append((tr("도면 범례", "Diagram legend"), tr(
                "초록 도달 / 주황 미도달 / 점선 접근 범위 · 용접부 투과·검출 성능은 대표 시험편으로 확인",
                "Green reached / orange unreached / dashed access range · Verify transmission and detection on a representative specimen")))
    elif inspection != "PAUT":
        coverage_rows.append((tr("계획 주사 범위", "Planned scan range"),
                              tr(*ut_scan) if ut_scan else tr("왕복 주사 위치 미지정", "Scan positions unspecified")))
    if inspection != "UT":
        coverage_rows.append((tr("커버리지 판정", "Coverage status"),
                              tr("미입증 · 검토용", "Not demonstrated · For review")))
    coverage_rows.append((tr("검토 메모", "Review notes"), field("remarks")))
    coverage = pairs(coverage_rows)
    laws = table((tr("탐촉자 · 빔셋", "Probe / beamset"), tr("변환자", "Transducer"), tr("웨지", "Wedge"), "MHz",
                  tr("소자 수 / 피치 mm", "Elements / pitch mm"), tr("시작 / 개구", "Start / aperture"),
                  tr("굴절각 / 빔 수", "Sweep / beams"), tr("배치 mm", "Position mm"),
                  tr("도면", "View")), rows)
    if ut_rows or inspection == "UT":
        ut_table = table((tr("제조사", "Manufacturer"), tr("모델", "Model"), "S/N", tr("굴절각", "Refracted angle"),
                          tr("빔 경로", "Beam path") if direct_only else tr("선택 스킵", "Selected skip"),
                          tr("입사점 거리 Y", "Entry distance Y"),
                          tr("도면", "View")), ut_rows)
        laws = ut_table if inspection == "UT" else laws + ut_table
    title = tr(f"{inspection} 검사 설정 및 빔 방향 검토서", f"{inspection} Inspection Setup and Beam Direction Review Sheet")
    lang = "en" if language == "English" else "ko"
    mode = "bilingual" if language == "한·영 병기" else "single"
    return f"""<!doctype html>
<html lang="{lang}"><head><meta charset="utf-8"><title>{title}</title>
<style>
@page {{ size:A4 landscape; margin:9mm; }}
* {{ box-sizing:border-box; }}
body {{ margin:0; color:#16283c; background:#e6edf3; font:10pt "Malgun Gothic","Noto Sans CJK KR",Arial,sans-serif; }}
.actions {{ max-width:279mm; margin:12px auto; display:flex; justify-content:flex-end; }}
button {{ background:#173e5e; color:white; padding:7px 14px; border:0; border-radius:4px; cursor:pointer; }}
main {{ width:min(279mm,100%); margin:auto; padding:8mm; background:#fff; }}
header {{ display:flex; align-items:center; justify-content:space-between; gap:16px; background:#173e5e; color:white; padding:10px 14px; }}
h1 {{ font-size:16pt; margin:0; }}
.status {{ white-space:nowrap; color:#ffe6a3; font-size:9pt; }}
.project {{ margin:7px 0; color:#425a70; overflow-wrap:anywhere; }}
section {{ margin-top:7px; }}
h2 {{ margin:0; padding:4px 8px; font-size:10pt; color:#173e5e; background:#e1edf6; border:1px solid #9ab0c4; break-after:avoid; }}
table {{ width:100%; border-collapse:collapse; font-size:8.5pt; table-layout:fixed; }}
th,td {{ border:1px solid #a6b8c9; padding:4px 6px; text-align:left; overflow-wrap:anywhere; white-space:pre-wrap; }}
thead th {{ background:#295673; color:#fff; font-weight:600; }}
tbody tr {{ break-inside:avoid; }}
tbody tr:nth-child(even) {{ background:#f2f7fb; }}
.pairs th {{ width:30%; background:#edf4f9; font-weight:600; }}
.pairing {{ display:grid; grid-template-columns:minmax(0, 3fr) minmax(0, 2fr); gap:9px; break-inside:avoid; }}
.pairing .pairs th {{ width:42%; }}
.diagram {{ height:57mm; display:flex; align-items:center; justify-content:center; border:1px solid #a6b8c9; background:#fff; }}
.diagram svg {{ width:100%; height:100%; }}
.foot {{ margin:6px 0 0; color:#425a70; font-size:8pt; }}
.bilingual h1 {{ font-size:13pt; }}
.bilingual .status {{ white-space:normal; text-align:right; max-width:150px; }}
@media print {{
  body {{ background:#fff; print-color-adjust:exact; -webkit-print-color-adjust:exact; }}
  .actions {{ display:none; }}
  main {{ padding:0; width:auto; margin:0; }}
  section {{ margin-top:5px; }}
  th,td {{ padding:3px 5px; }}
  .pairing th,.pairing td {{ padding:2px 5px; line-height:1.15; }}
  .diagram {{ height:39mm; }}
  .foot {{ margin-top:4px; font-size:7.5pt; }}
  .bilingual table {{ font-size:7.5pt; line-height:1.14; }}
  .bilingual th,.bilingual td {{ padding:2px 4px; }}
  .bilingual .diagram {{ height:39mm; }}
  .bilingual .foot {{ font-size:7pt; }}
}}
</style></head><body class="{mode}">
<div class="actions"><button type="button" onclick="window.print()">{tr("인쇄 / PDF 저장", "Print / Save as PDF")}</button></div>
<main>
<header><h1>{title}</h1><span class="status">{tr("주사 계획 · 검토용", "Scan plan · For review") if inspection == "UT" else tr("검토용 · 커버리지 미입증", "Review only · Coverage not demonstrated")}</span></header>
<p class="project">{tr("프로젝트 / 용접부 ID", "Project / weld ID")} · {cell(field("project"))}</p>
<section><h2>1. {tr("기본 입력 조건", "Basic inputs")}</h2>{basic}</section>
<section><h2>2. {tr("일반 UT 탐촉자 및 입사점", "Conventional UT probes and entry points") if inspection == "UT" else tr("탐촉자 및 빔셋", "Probes and beamsets")}</h2>{laws}</section>
<div class="pairing">
<section><h2>3. {tr(f"{inspection} 스캔 플랜 · 단면", f"{inspection} scan plan · cross-section")}</h2><div class="diagram">{diagram}</div></section>
<section><h2>4. {tr("장비 설정", "Instrument settings")}</h2>{settings}</section>
</div>
<section><h2>5. {tr("검사 범위 및 검토 기록", "Examination volume and review record")}</h2>{coverage}</section>
<p class="foot">{tr("도면은 기하 빔 모델입니다. 실제 초점 법칙이나 검증된 검사 커버리지를 대신하지 않습니다.",
                     "The schematic uses a geometric beam model. It does not replace instrument focal laws or validated coverage.")}</p>
</main></body></html>"""
