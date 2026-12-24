param([Parameter(Mandatory=$true)][string]$Destination)
$ErrorActionPreference='Stop'
$excel=New-Object -ComObject Excel.Application
$excel.Visible=$false; $excel.DisplayAlerts=$false
$navy=7951927; $blue=15917529; $yellow=13431551; $gray=15921906; $white=16777215
try {
  $wb=$excel.Workbooks.Add()
  while($wb.Worksheets.Count -gt 1){$wb.Worksheets.Item($wb.Worksheets.Count).Delete()}
  $tb=$wb.Worksheets.Item(1); $tb.Name='시간축 직선성'
  $amp=$wb.Worksheets.Add(); $amp.Name='증폭 직선성'
  foreach($ws in @($tb,$amp)){$ws.Cells.Font.Name='Arial';$ws.Cells.Font.Size=9;$ws.Cells.VerticalAlignment=-4108;$ws.Activate();$excel.ActiveWindow.DisplayGridlines=$false}

  $tb.Columns('A').ColumnWidth=23
  foreach($c in 'B','C','D','E','F','G','H','I','J','K'){$tb.Columns($c).ColumnWidth=10}
  $tb.Range('A1:K1').Merge();$tb.Range('A1').Value2='PAUT 시간축 직선성 점검 기록 / PAUT Time-Base Linearity Check Record'
  $tb.Range('A1:K1').Font.Bold=$true;$tb.Range('A1:K1').Font.Size=14;$tb.Range('A1:K1').Font.Color=$navy;$tb.Range('A1:K1').HorizontalAlignment=-4108
  $rows=@(
    @('A3','프로젝트 / Project','B3:E3','RUWAIS LNG Project','F3','절차서 / Procedure No.','G3:K3','SIS H 264 KI Rev.0'),
    @('A4','장비 모델 / Unit Model','B4:E4','OMNISCAN X3 (64:128PR)','F4','장비 번호 / Unit S/N','G4:K4','QC-0093084'),
    @('A5','점검일 / Check Date','B5:E5','','F5','검사원 / Examiner','G5:K5','주진철'),
    @('A6','SW / Version','B6:E6','OMNIPC 6.0','F6','시험편 / Ref. Block','G6:K6','IIW Block (25 mm section)'),
    @('A7','점검 사유 / Reason','B7:K7','연간 장비 성능점검 / Annual equipment performance check','','','','')
  )
  foreach($x in $rows){$tb.Range($x[0]).Value2=$x[1];$tb.Range($x[0]).Interior.Color=$blue;$tb.Range($x[0]).Font.Bold=$true;$tb.Range($x[2]).Merge();$tb.Range($x[2]).Value2=$x[3];$tb.Range($x[2]).Interior.Color=$yellow;$tb.Range($x[2]).IndentLevel=1;if($x[4]){$tb.Range($x[4]).Value2=$x[5];$tb.Range($x[4]).Interior.Color=$blue;$tb.Range($x[4]).Font.Bold=$true;$tb.Range($x[6]).Merge();$tb.Range($x[6]).Value2=$x[7];$tb.Range($x[6]).Interior.Color=$yellow;$tb.Range($x[6]).IndentLevel=1}}
  $tb.Range('A3:K7').Borders.LineStyle=1
  $tb.Range('A9:K9').Merge();$tb.Range('A9').Value2='판정 기준 / Acceptance Criteria';$tb.Range('A9:K9').Interior.Color=$navy;$tb.Range('A9:K9').Font.Color=$white;$tb.Range('A9:K9').Font.Bold=$true
  $tb.Range('A10:K11').Merge();$tb.Range('A10').Value2='IIW 블록 25 mm 구간에서 최소 10개의 다중 저면반사를 측정하며, 각 위치 오차는 ±0.5 mm 이내이어야 한다. / Measure at least 10 multiple backwall echoes on the 25 mm section of an IIW block. Each position error shall be within ±0.5 mm.';$tb.Range('A10:K11').WrapText=$true;$tb.Range('A10:K11').Interior.Color=$yellow;$tb.Range('A10:K11').Borders.LineStyle=1
  $tb.Range('A13').Value2='항목 / Item';for($i=1;$i -le 10;$i++){$tb.Cells.Item(13,$i+1).Value2=('Echo '+$i)}
  $tb.Range('A13:K13').Interior.Color=$navy;$tb.Range('A13:K13').Font.Color=$white;$tb.Range('A13:K13').Font.Bold=$true;$tb.Range('A13:K13').HorizontalAlignment=-4108
  $tb.Range('A14').Value2='기준 위치 / Expected (mm)';$tb.Range('A15').Value2='측정 위치 / Measured (mm)';$tb.Range('A16').Value2='오차 / Error (mm)';$tb.Range('A17').Value2='판정 / Result'
  for($i=1;$i -le 10;$i++){$col=$i+1;$letter=[char](64+$col);$tb.Cells.Item(14,$col).Value2=[double](25*$i);$tb.Cells.Item(16,$col).Formula=('=IF({0}15="","",{0}15-{0}14)' -f $letter);$tb.Cells.Item(17,$col).Formula=('=IF({0}15="","",IF(ABS({0}16)<=0.5,"적합","부적합"))' -f $letter)}
  $tb.Range('B15:K15').Interior.Color=$yellow;$tb.Range('B16:K17').Interior.Color=$gray;$tb.Range('A14:A17').Interior.Color=$blue;$tb.Range('A14:A17').Font.Bold=$true;$tb.Range('A13:K17').Borders.LineStyle=1;$tb.Range('B14:K16').NumberFormat='0.0'
  $tb.Range('A19:C19').Merge();$tb.Range('A19').Value2='최대 절대오차 / Max. Abs. Error';$tb.Range('D19:E19').Merge();$tb.Range('D19').Formula='=IF(COUNT(B16:K16)=0,"",MAX(MAX(B16:K16),-MIN(B16:K16)))';$tb.Range('F19:G19').Merge();$tb.Range('F19').Value2='종합판정 / Overall Result';$tb.Range('H19:K19').Merge();$tb.Range('H19').Formula='=IF(COUNT(B15:K15)<10,"미입력",IF(COUNTIF(B17:K17,"부적합")>0,"부적합","적합"))'
  $tb.Range('A19:C19,F19:G19').Interior.Color=$blue;$tb.Range('A19:C19,F19:G19').Font.Bold=$true;$tb.Range('D19:E19,H19:K19').Interior.Color=$gray;$tb.Range('A19:K19').Borders.LineStyle=1
  $tb.Range('A21:A23').Merge();$tb.Range('A21').Value2='점검 결과 / 조치사항'+[Environment]::NewLine+'Inspection Results / Corrective Actions';$tb.Range('B21:K23').Merge();$tb.Range('A21:A23').Interior.Color=$blue;$tb.Range('B21:K23').Interior.Color=$yellow;$tb.Range('A21:K23').Borders.LineStyle=1
  $tb.Range('A25').Value2='점검자 / Examiner';$tb.Range('B25:D25').Merge();$tb.Range('E25').Value2='서명 / Signature';$tb.Range('F25:G25').Merge();$tb.Range('H25').Value2='검토자 / Reviewer';$tb.Range('I25:K25').Merge();$tb.Range('A26').Value2='승인자 / Approver';$tb.Range('B26:D26').Merge();$tb.Range('E26').Value2='서명 / Signature';$tb.Range('F26:G26').Merge();$tb.Range('H26').Value2='승인일 / Approval Date';$tb.Range('I26:K26').Merge();$tb.Range('A25:A26,E25:E26,H25:H26').Interior.Color=$blue;$tb.Range('B25:D26,F25:G26,I25:K26').Interior.Color=$yellow;$tb.Range('A25:K26').Borders.LineStyle=1
  $tb.PageSetup.Orientation=2;$tb.PageSetup.PaperSize=9;$tb.PageSetup.Zoom=$false;$tb.PageSetup.FitToPagesWide=1;$tb.PageSetup.FitToPagesTall=1;$tb.PageSetup.LeftMargin=$excel.InchesToPoints(0.25);$tb.PageSetup.RightMargin=$excel.InchesToPoints(0.25);$tb.PageSetup.CenterHorizontally=$true;$tb.PageSetup.CenterFooter='Page &P / &N';$tb.PageSetup.PrintArea='$A$1:$K$26'

  $amp.Columns('A').ColumnWidth=8;foreach($c in 'B','C','D','E','F','G','H','I','J','K','L'){$amp.Columns($c).ColumnWidth=9};$amp.Columns('M').ColumnWidth=12
  $starts=@(1,39,77,115);$groupRows=@()
  for($g=0;$g -lt 4;$g++){
    $s=$starts[$g];$first=$g*16+1;$last=$first+15
    $amp.Range("A$s:M$s").Merge();$amp.Range("A$s").Value2='PAUT 증폭 직선성 점검 기록 / PAUT Amplitude Control Linearity Check Record';$amp.Range("A$s:M$s").Font.Bold=$true;$amp.Range("A$s:M$s").Font.Size=13;$amp.Range("A$s:M$s").Font.Color=$navy;$amp.Range("A$s:M$s").HorizontalAlignment=-4108
    $amp.Range("A$($s+2)").Value2='장비 / Unit';$amp.Range("B$($s+2):E$($s+2)").Merge();$amp.Range("B$($s+2)").Value2='OMNISCAN X3 (64:128PR)';$amp.Range("F$($s+2)").Value2='S/N';$amp.Range("G$($s+2):I$($s+2)").Merge();$amp.Range("G$($s+2)").Value2='QC-0093084';$amp.Range("J$($s+2)").Value2='채널 / Channels';$amp.Range("K$($s+2):M$($s+2)").Merge();$amp.Range("K$($s+2)").Value2="$first-$last"
    $amp.Range("A$($s+3)").Value2='점검일 / Date';$amp.Range("B$($s+3):E$($s+3)").Merge();$amp.Range("F$($s+3)").Value2='검사원 / Examiner';$amp.Range("G$($s+3):I$($s+3)").Merge();$amp.Range("G$($s+3)").Value2='주진철';$amp.Range("J$($s+3)").Value2='SW / Version';$amp.Range("K$($s+3):M$($s+3)").Merge();$amp.Range("K$($s+3)").Value2='OMNIPC 6.0'
    $amp.Range("A$($s+4)").Value2='시험편 / Block';$amp.Range("B$($s+4):E$($s+4)").Merge();$amp.Range("B$($s+4)").Value2='IIW Block (25 mm section)';$amp.Range("F$($s+4)").Value2='절차서 / Procedure';$amp.Range("G$($s+4):M$($s+4)").Merge();$amp.Range("G$($s+4)").Value2='SIS H 264 KI Rev.0, 5.1.2'
    $amp.Range("A$($s+2):M$($s+4)").Borders.LineStyle=1;$amp.Range("A$($s+2),F$($s+2),J$($s+2),A$($s+3),F$($s+3),J$($s+3),A$($s+4),F$($s+4)").Interior.Color=$blue;$amp.Range("A$($s+2),F$($s+2),J$($s+2),A$($s+3),F$($s+3),J$($s+3),A$($s+4),F$($s+4)").Font.Bold=$true
    $amp.Range("A$($s+6):M$($s+6)").Merge();$amp.Range("A$($s+6)").Value2='판정 기준 / Acceptance Criteria';$amp.Range("A$($s+6):M$($s+6)").Interior.Color=$navy;$amp.Range("A$($s+6):M$($s+6)").Font.Color=$white;$amp.Range("A$($s+6):M$($s+6)").Font.Bold=$true
    $amp.Range("A$($s+7):M$($s+9)").Merge();$amp.Range("A$($s+7)").Value2='+1 dB: 42-47% | +2 dB: 48-52% | +4 dB: 60-66% | +6 dB: 77-83% | 100%에서 -6 dB / From 100% at -6 dB: 47-53%'+[Environment]::NewLine+'기준 신호를 40% FSH로 설정하고 각 증분 후 40%로 복귀함을 확인합니다. 모든 펄서·수신 채널을 점검합니다. / Set the reference to 40% FSH, confirm return to 40% after each increment, and test every pulser-receiver channel.';$amp.Range("A$($s+7):M$($s+9)").WrapText=$true;$amp.Range("A$($s+7):M$($s+9)").Interior.Color=$yellow;$amp.Range("A$($s+7):M$($s+9)").Borders.LineStyle=1
    $hdr=$s+11;$headers=@('채널 / Channel','기준 40% / Baseline','+1 dB 측정','판정','+2 dB 측정','판정','+4 dB 측정','판정','+6 dB 측정','판정','-6 dB 측정','판정','채널 판정');for($j=0;$j -lt 13;$j++){$amp.Cells.Item($hdr,$j+1).Value2=$headers[$j]};$amp.Range("A$hdr:M$hdr").WrapText=$true;$amp.Range("A$hdr:M$hdr").Interior.Color=$navy;$amp.Range("A$hdr:M$hdr").Font.Color=$white;$amp.Range("A$hdr:M$hdr").Font.Bold=$true;$amp.Range("A$hdr:M$hdr").HorizontalAlignment=-4108
    $ds=$hdr+1;$de=$ds+15
    for($q=0;$q -lt 16;$q++){$rr=$ds+$q;$amp.Cells.Item($rr,1).Value2=[double]($first+$q);$amp.Cells.Item($rr,4).Formula=('=IF(C{0}="","",IF(AND(C{0}>=42,C{0}<=47),"적합","부적합"))' -f $rr);$amp.Cells.Item($rr,6).Formula=('=IF(E{0}="","",IF(AND(E{0}>=48,E{0}<=52),"적합","부적합"))' -f $rr);$amp.Cells.Item($rr,8).Formula=('=IF(G{0}="","",IF(AND(G{0}>=60,G{0}<=66),"적합","부적합"))' -f $rr);$amp.Cells.Item($rr,10).Formula=('=IF(I{0}="","",IF(AND(I{0}>=77,I{0}<=83),"적합","부적합"))' -f $rr);$amp.Cells.Item($rr,12).Formula=('=IF(K{0}="","",IF(AND(K{0}>=47,K{0}<=53),"적합","부적합"))' -f $rr);$amp.Cells.Item($rr,13).Formula=('=IF(OR(B{0}="",C{0}="",E{0}="",G{0}="",I{0}="",K{0}=""),"미입력",IF(COUNTIF(D{0}:L{0},"부적합")>0,"부적합","적합"))' -f $rr)}
    $amp.Range("B$ds:C$de,E$ds:E$de,G$ds:G$de,I$ds:I$de,K$ds:K$de").Interior.Color=$yellow;$amp.Range("D$ds:D$de,F$ds:F$de,H$ds:H$de,J$ds:J$de,L$ds:M$de").Interior.Color=$gray;$amp.Range("A$ds:A$de").Interior.Color=$blue;$amp.Range("A$hdr:M$de").Borders.LineStyle=1;$amp.Range("B$ds:K$de").NumberFormat='0.0'
    $gr=$de+2;$groupRows+=$gr;$amp.Range("A$gr:C$gr").Merge();$amp.Range("A$gr").Value2="채널 $first-$last 판정 / Group Result";$amp.Range("D$gr:F$gr").Merge();$amp.Range("D$gr").Formula=('=IF(COUNTIF(M{0}:M{1},"미입력")>0,"미입력",IF(COUNTIF(M{0}:M{1},"부적합")>0,"부적합","적합"))' -f $ds,$de);$amp.Range("G$gr:I$gr").Merge();$amp.Range("G$gr").Value2='전체 판정 / Overall Result';$amp.Range("J$gr:M$gr").Merge();if($g -lt 3){$amp.Range("J$gr").Value2='최종 페이지에서 판정 / See final page'}else{$amp.Range("J$gr").Formula=('=IF(COUNTIF(D{0},"미입력")+COUNTIF(D{1},"미입력")+COUNTIF(D{2},"미입력")+COUNTIF(D{3},"미입력")>0,"미입력",IF(COUNTIF(D{0},"부적합")+COUNTIF(D{1},"부적합")+COUNTIF(D{2},"부적합")+COUNTIF(D{3},"부적합")>0,"부적합","적합"))' -f $groupRows[0],$groupRows[1],$groupRows[2],$groupRows[3])};$amp.Range("A$gr:C$gr,G$gr:I$gr").Interior.Color=$blue;$amp.Range("A$gr:C$gr,G$gr:I$gr").Font.Bold=$true;$amp.Range("D$gr:F$gr,J$gr:M$gr").Interior.Color=$gray;$amp.Range("A$gr:M$gr").Borders.LineStyle=1
    $sig=$gr+2;$amp.Range("A$sig").Value2='점검자 / Examiner';$amp.Range("B$sig:D$sig").Merge();$amp.Range("E$sig").Value2='서명 / Signature';$amp.Range("F$sig:H$sig").Merge();$amp.Range("I$sig").Value2='검토자 / Reviewer';$amp.Range("J$sig:M$sig").Merge();$amp.Range("A$sig,E$sig,I$sig").Interior.Color=$blue;$amp.Range("B$sig:D$sig,F$sig:H$sig,J$sig:M$sig").Interior.Color=$yellow;$amp.Range("A$sig:M$sig").Borders.LineStyle=1
  }
  $amp.PageSetup.Orientation=2;$amp.PageSetup.PaperSize=9;$amp.PageSetup.Zoom=$false;$amp.PageSetup.FitToPagesWide=1;$amp.PageSetup.FitToPagesTall=4;$amp.PageSetup.LeftMargin=$excel.InchesToPoints(0.2);$amp.PageSetup.RightMargin=$excel.InchesToPoints(0.2);$amp.PageSetup.CenterHorizontally=$true;$amp.PageSetup.CenterFooter='Page &P / &N';$amp.PageSetup.PrintArea='$A$1:$M$150'
  $wb.SaveAs($Destination,51)
  Write-Output "TB_PAGES=$($tb.PageSetup.Pages.Count)";Write-Output "AMP_PAGES=$($amp.PageSetup.Pages.Count)"
  $wb.Close($false)
} catch {
  Write-Output ("ERROR_LINE="+$_.InvocationInfo.ScriptLineNumber)
  Write-Output ("ERROR_TEXT="+$_.InvocationInfo.Line)
  throw
} finally {$excel.Quit();[Runtime.InteropServices.Marshal]::ReleaseComObject($excel)|Out-Null}
