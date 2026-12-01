"""2026 중앙지사 단가계약의 감독 확인 계약내역서."""

from site_apps.central.src.services.billing_print_layout import fit_billing_print_frame


CONTRACT_ITEMS = (
    ("PAUT", "300A 이상", 129, "m", 65200, 37559, ""),
    ("PAUT", "300A 이상, 야간", 624, "m", 97800, 37559, ""),
    ("PAUT", "250A", 4, "m", 76163, 37559, ""),
    ("PAUT", "250A, 야간", 1, "m", 114243, 37559, ""),
    ("PAUT", "200A", 4, "m", 87348, 37559, ""),
    ("PAUT", "200A, 야간", 2, "m", 131021, 37559, ""),
    ("PAUT", "150A-125A", 1, "m", 98560, 38229, "가물량 반영"),
    ("PAUT", "150A-125A, 야간", 1, "m", 147841, 38229, "가물량 반영"),
    ("PAUT", "100A 이하", 1, "m", 92362, 38229, "가물량 반영"),
    ("PAUT", "100A 이하, 야간", 1, "m", 138544, 38229, "가물량 반영"),
    ("RT", '3 1/3 x 12"', 293, "매", 51885, 9274, ""),
    ("RT", '3 1/3 x 12", 야간', 43, "매", 77833, 9274, ""),
    ("RT", '3 1/3 x 6"', 105, "매", 51885, 8044, ""),
    ("RT", '3 1/3 x 6", 야간', 49, "매", 77833, 8044, ""),
    ("MT", "", 26, "m", 29771, 411, ""),
    ("MT", "야간", 1, "m", 44659, 411, ""),
    ("PT", "", 26, "m", 30847, 1177, ""),
    ("PT", "야간", 1, "m", 46272, 1177, ""),
)

METHOD_NAMES = {
    "PAUT": "위상배열초음파검사(PAUT)",
    "RT": "방사선투과검사(RT)",
    "MT": "자분탐상검사(MT)",
    "PT": "액체침투탐상검사(PT)",
}


def write_contract_sheet(sheet):
    sheet.Name = "계약내역서"
    for row, title in (
        (1, "설 계 내 역 서(총액)"),
        (2, "용역명 : 2026년 중앙지사 열수송관 비파괴검사용역 단가계약"),
    ):
        sheet.Range(f"A{row}:L{row}").Merge()
        sheet.Cells(row, 1).Value = title
    sheet.Range("A1").Font.Size = 18
    sheet.Range("A1").HorizontalAlignment = -4108
    sheet.Range("A3:L4").Value = [
        ("공종", "", "규격", "수량", "단위", "직접인건비", "", "직접경비", "", "합계", "", "비고"),
        ("", "", "", "", "", "단가", "금액", "단가", "금액", "단가", "금액", ""),
    ]
    for address in ("A3:B4", "C3:C4", "D3:D4", "E3:E4", "F3:G3", "H3:I3", "J3:K3", "L3:L4"):
        sheet.Range(address).Merge()
    sheet.Range("A5:L5").Merge()
    sheet.Range("A5").Value = "□ 비파괴검사용역비"

    for index, (method, spec, qty, unit, labor, expense, note) in enumerate(CONTRACT_ITEMS, 1):
        row = index + 5
        sheet.Range(f"A{row}:L{row}").Formula = [(
            f"{index})", METHOD_NAMES[method], spec, qty, unit, labor,
            f"=INT(D{row}*F{row})", expense, f"=INT(D{row}*H{row})",
            f"=F{row}+H{row}", f"=INT(D{row}*J{row})", note,
        )]

    sheet.Range("G24").Formula = "=SUM(G6:G23)"
    sheet.Range("I24").Formula = "=SUM(I6:I23)"
    sheet.Range("C25:D26").Value = [
        ("직접인건비의 110%", 1.1),
        ("직접인건비+제경비의 20%", 0.2),
    ]
    sheet.Range("D25:D26").NumberFormat = "0%"
    sheet.Range("J25").Formula = "=ROUND(G24*D25,0)"
    sheet.Range("J26").Formula = "=ROUND((G24+J25)*D26,0)"
    for row, label, amount, note in (
        (24, "직접비 계", "=SUM(K6:K23)", ""),
        (25, "제경비", "=J25", ""),
        (26, "기술료", "=J26", ""),
        (27, "간접비 계", "=SUM(K25:K26)", ""),
        (28, "순용역비 계", "=K24+K27", ""),
        (29, "원자력 안전부담금", 343000, "실적정산"),
        (30, "손해배상공제 수수료", 1613000, "실적정산"),
        (31, "(조정금액)", "=TRUNC(SUM(K28:K30),-3)-SUM(K28:K30)", "천단위 미만 절사"),
        (32, "공급가액", "=SUM(K28:K31)", "부가세별도"),
        (33, "부가세", "=INT(K32*10%)", ""),
        (34, "총 용역비", "=K32+K33", "부가세포함"),
    ):
        sheet.Range(f"A{row}:B{row}").Merge()
        sheet.Cells(row, 1).Value = label
        sheet.Cells(row, 11).Formula = amount
        sheet.Cells(row, 12).Value = note

    sheet.Range("A3:L34").Borders.LineStyle = 1
    sheet.Range("A3:L34").ShrinkToFit = True
    sheet.Range("A1:L34").VerticalAlignment = -4108  # xlCenter
    for address in ("A3:L4", "A6:A23", "C6:E23", "D25:D26"):
        sheet.Range(address).HorizontalAlignment = -4108  # xlCenter
    for address in ("A2:L2", "A5:L5", "B6:B23", "A24:B34", "C25:C26", "L6:L34"):
        text_range = sheet.Range(address)
        text_range.HorizontalAlignment = -4131  # xlLeft
        text_range.IndentLevel = 1
    sheet.Range("F6:K34").HorizontalAlignment = -4152  # xlRight
    sheet.Range("F6:K34").NumberFormat = '#,##0;-#,##0;"-"'
    for address in ("A1:L1", "A3:L4", "A24:L24", "A32:L34"):
        sheet.Range(address).Font.Bold = True
    sheet.Range("A3:L4").Interior.Color = 14277081
    for col, width in enumerate((6, 33, 32, 8, 7, 13, 14, 13, 14, 14, 15, 19), 1):
        sheet.Columns(col).ColumnWidth = width
    sheet.Rows(1).RowHeight = 28
    sheet.Rows(2).RowHeight = 19
    fit_billing_print_frame(sheet, "L34", spacer_row=2)
