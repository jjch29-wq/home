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


def section_svg(canvas, language="한국어"):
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
    svg_label = escape(report_label(language, "PAUT 단면 스케치", "PAUT cross-section"), quote=True)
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


def render_review_sheet(data, metadata, diagram):
    piece = data["piece"]
    outline = piece["outline"]
    language = metadata.get("language", REPORT_LANGUAGES[0])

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
    ranges = []
    increments = set()
    for probe in data["probes"]:
        hardware = probe["hardware"]
        mount = hardware.get("side_mount")
        position = (f"{tr('측면', 'Side')} Y {fmt(-mount['depth'])}" if mount else
                    f"{tr('상면', 'Top')} X {fmt(probe['position'] + (9 if probe['position'] < 0 else -9))}")
        visible = hardware["show_wedge"] and probe["enabled"]
        probe_name = probe["label"]
        for ko, en in (("듀얼 PA", "Dual PA"), ("일반 UT", "Conventional UT"), ("송신", "Tx"), ("수신", "Rx")):
            probe_name = probe_name.replace(ko, tr(ko, en))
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
                         fmt(hardware["frequency"]), f'{hardware["elements"]} / {fmt(hardware["pitch"])}',
                         aperture, detail, f'{position} · Z {fmt(probe["scan_z"])}',
                         tr("표시", "Shown") if visible else tr("숨김", "Hidden")))
    sweep = f"{fmt(min(a for a, _ in ranges))}-{fmt(max(b for _, b in ranges))}°" if ranges else "-"
    step = f"{fmt(next(iter(increments)))}°" if len(increments) == 1 else (tr("빔셋별 상이", "Varies by beamset") if increments else "-")
    dimensions = f'{fmt(piece["piece_length"])} × {fmt(piece["piece_width"])} × {fmt(piece["thickness"])} mm'
    if outline:
        span = outline["top"][-1][0] - outline["top"][0][0]
        dimensions = f'X {fmt(span)} mm · {tr("폭", "Width")} {fmt(piece["piece_width"])} mm · {tr("두께는 외곽선 참조", "Thickness per outline")}'
    shape = piece["piece_shape"]
    shape_name = tr(shape, {"평판": "Flat plate", "경사 단면": "Sloped section", "사용자 지정": "Custom",
                            "직접 그린 외곽선": "Drawn outline"}.get(shape, shape))
    basic = pairs(((tr("형상 / 치수", "Geometry / dimensions"), f'{shape_name} · {dimensions}'),
                   (tr("재질 / 횡파 음속", "Material / shear velocity"), f'{piece["material"]} · {fmt(piece["shear"])} mm/µs'),
                   (tr("굴절각 범위 / 간격", "Sweep / step"), f"{sweep} / {step}"),
                   (tr("용접부", "Weld"), tr("외곽선 참조", "See drawn outline") if outline else
                    f'{tr("베벨", "Bevel")} {fmt(data["weld"][1])}° · {tr("루트 간격", "Root gap")} {fmt(data["weld"][3])} mm')))
    settings = pairs((tr(label, INSTRUMENT_LABELS_EN[key]), field(key)) for key, label in INSTRUMENT_FIELDS)
    coverage = pairs(((tr("요구 검사 범위 / 근거", "Examination volume / basis"), field("exam_volume")),
                      (tr("커버리지 판정", "Coverage status"), tr("미입증 · 검토용", "Not demonstrated · For review")),
                      (tr("검토 메모", "Review notes"), field("remarks"))))
    laws = table((tr("탐촉자 · 빔셋", "Probe / beamset"), tr("변환자", "Transducer"), tr("웨지", "Wedge"), "MHz",
                  tr("소자 수 / 피치 mm", "Elements / pitch mm"), tr("시작 / 개구", "Start / aperture"),
                  tr("굴절각 / 빔 수", "Sweep / beams"), tr("배치 mm", "Position mm"),
                  tr("도면", "View")), rows)
    title = tr("PAUT 검사 설정 및 빔 방향 검토서", "PAUT Inspection Setup and Beam Direction Review Sheet")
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
<header><h1>{title}</h1><span class="status">{tr("검토용 · 커버리지 미입증", "Review only · Coverage not demonstrated")}</span></header>
<p class="project">{tr("프로젝트 / 용접부 ID", "Project / weld ID")} · {cell(field("project"))}</p>
<section><h2>1. {tr("기본 입력 조건", "Basic inputs")}</h2>{basic}</section>
<section><h2>2. {tr("탐촉자 및 빔셋", "Probes and beamsets")}</h2>{laws}</section>
<div class="pairing">
<section><h2>3. {tr("PAUT 스캔 플랜 · 단면", "PAUT scan plan · cross-section")}</h2><div class="diagram">{diagram}</div></section>
<section><h2>4. {tr("장비 설정", "Instrument settings")}</h2>{settings}</section>
</div>
<section><h2>5. {tr("검사 범위 및 검토 기록", "Examination volume and review record")}</h2>{coverage}</section>
<p class="foot">{tr("도면은 기하 빔 모델입니다. 실제 초점 법칙이나 검증된 검사 커버리지를 대신하지 않습니다.",
                     "The schematic uses a geometric beam model. It does not replace instrument focal laws or validated coverage.")}</p>
</main></body></html>"""
