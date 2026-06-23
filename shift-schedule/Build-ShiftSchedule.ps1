param(
    [string]$OutputPath = (Join-Path $PSScriptRoot "outputs\shift_schedule_auto_builder.xlsx"),
    [datetime]$MonthStart = [datetime]"2026-07-01"
)

$ErrorActionPreference = "Stop"

# ----------------------------------------------------------------------------
# Style indices (must match cellXfs order in $styles below)
# ----------------------------------------------------------------------------
$Style = @{
    Date    = 5
    Time    = 6
    Duration = 7
    Input   = 8
    Formula = 9
    Number  = 10
}

# ----------------------------------------------------------------------------
# Generic OpenXML helpers
# ----------------------------------------------------------------------------
function Escape-Xml {
    param([AllowNull()][object]$Value)
    if ($null -eq $Value) { return "" }
    return [System.Security.SecurityElement]::Escape([string]$Value)
}

function Get-ColName {
    param([int]$Index)
    $name = ""
    while ($Index -gt 0) {
        $mod = ($Index - 1) % 26
        $name = [char](65 + $mod) + $name
        $Index = [math]::Floor(($Index - $mod) / 26)
    }
    return $name
}

function New-Cell {
    param(
        [string]$Ref,
        [AllowNull()][object]$Value,
        [int]$Style = 0,
        [ValidateSet("String", "Number", "Formula")]
        [string]$Type = "String"
    )

    $styleAttr = if ($Style -gt 0) { " s=`"$Style`"" } else { "" }
    if ($Type -eq "Formula") {
        return "<c r=`"$Ref`"$styleAttr><f>$(Escape-Xml $Value)</f></c>"
    }
    if ($Type -eq "Number") {
        if ($null -eq $Value -or $Value -eq "") {
            return "<c r=`"$Ref`"$styleAttr/>"
        }
        return "<c r=`"$Ref`"$styleAttr><v>$Value</v></c>"
    }
    if ($null -eq $Value -or $Value -eq "") {
        return "<c r=`"$Ref`"$styleAttr/>"
    }
    return "<c r=`"$Ref`"$styleAttr t=`"inlineStr`"><is><t>$(Escape-Xml $Value)</t></is></c>"
}

function New-Row {
    param(
        [int]$RowNumber,
        [object[]]$Cells
    )
    return "<row r=`"$RowNumber`">$($Cells -join '')</row>"
}

function New-WorksheetXml {
    param(
        [string]$Dimension,
        [string]$ColumnsXml,
        [string[]]$Rows,
        [string]$Extras = "",
        [int]$FreezeRow = 0
    )
    if ($FreezeRow -gt 0) {
        $pane = "<sheetViews><sheetView workbookViewId=`"0`"><pane ySplit=`"$FreezeRow`" topLeftCell=`"A$($FreezeRow + 1)`" activePane=`"bottomLeft`" state=`"frozen`"/><selection pane=`"bottomLeft`"/></sheetView></sheetViews>"
    } else {
        $pane = "<sheetViews><sheetView workbookViewId=`"0`"/></sheetViews>"
    }
    return "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><worksheet xmlns=`"http://schemas.openxmlformats.org/spreadsheetml/2006/main`" xmlns:r=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships`"><dimension ref=`"$Dimension`"/>$pane<sheetFormatPr defaultRowHeight=`"18`"/>$ColumnsXml<sheetData>$($Rows -join '')</sheetData>$Extras<pageMargins left=`"0.7`" right=`"0.7`" top=`"0.75`" bottom=`"0.75`" header=`"0.3`" footer=`"0.3`"/></worksheet>"
}

function To-OADateNumber {
    param([datetime]$Date)
    return [math]::Round($Date.ToOADate(), 10).ToString([System.Globalization.CultureInfo]::InvariantCulture)
}

function To-TimeNumber {
    param([string]$Time)
    if ([string]::IsNullOrWhiteSpace($Time)) { return "" }
    $ts = [TimeSpan]::Parse($Time, [System.Globalization.CultureInfo]::InvariantCulture)
    return [math]::Round($ts.TotalDays, 10).ToString([System.Globalization.CultureInfo]::InvariantCulture)
}

function Test-XmlPart {
    <# Parses generated XML to fail fast (with a clear part name) on malformed markup. #>
    param(
        [string]$Name,
        [string]$Xml
    )
    try {
        [xml]$null = $Xml
    } catch {
        throw "Generated XML part '$Name' is not well-formed: $($_.Exception.Message)"
    }
}

function Write-XmlFile {
    param(
        [string]$Root,
        [string]$RelativePath,
        [string]$Content
    )
    $path = Join-Path $Root $RelativePath
    $dir = Split-Path $path -Parent
    New-Item -ItemType Directory -Force -Path $dir | Out-Null
    [System.IO.File]::WriteAllText($path, $Content, (New-Object System.Text.UTF8Encoding $false))
}

# ----------------------------------------------------------------------------
# Static package parts (content types / relationships / workbook / styles)
# ----------------------------------------------------------------------------
function Get-ContentTypesXml {
    return @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>
'@
}

function Get-RootRelsXml {
    return @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
'@
}

function Get-WorkbookXml {
    return @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="24830"/>
  <workbookPr date1904="0"/>
  <bookViews><workbookView xWindow="0" yWindow="0" windowWidth="21000" windowHeight="12000"/></bookViews>
  <sheets>
    <sheet name="スタッフ設定" sheetId="1" r:id="rId1"/>
    <sheet name="必要人数設定" sheetId="2" r:id="rId2"/>
    <sheet name="シフト表" sheetId="3" r:id="rId3"/>
    <sheet name="集計" sheetId="4" r:id="rId4"/>
  </sheets>
  <calcPr calcId="191029" fullCalcOnLoad="1" forceFullCalc="1"/>
</workbook>
'@
}

function Get-WorkbookRelsXml {
    return @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
'@
}

function Get-StylesXml {
    return @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="4">
    <numFmt numFmtId="164" formatCode="yyyy/m/d"/>
    <numFmt numFmtId="165" formatCode="h:mm"/>
    <numFmt numFmtId="166" formatCode="[h]:mm"/>
    <numFmt numFmtId="167" formatCode="0.00"/>
  </numFmts>
  <fonts count="5">
    <font><sz val="11"/><color rgb="FF111827"/><name val="Arial"/></font>
    <font><b/><sz val="16"/><color rgb="FFFFFFFF"/><name val="Arial"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Arial"/></font>
    <font><b/><sz val="11"/><color rgb="FF111827"/><name val="Arial"/></font>
    <font><sz val="10"/><color rgb="FF374151"/><name val="Arial"/></font>
  </fonts>
  <fills count="8">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF0F766E"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF2563EB"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE0F2FE"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFBEB"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border><left style="thin"><color rgb="FFD1D5DB"/></left><right style="thin"><color rgb="FFD1D5DB"/></right><top style="thin"><color rgb="FFD1D5DB"/></top><bottom style="thin"><color rgb="FFD1D5DB"/></bottom><diagonal/></border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="11">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="167" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
  <dxfs count="3">
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/></patternFill></fill><font><color rgb="FF991B1B"/><b/></font></dxf>
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFFF7ED"/></patternFill></fill><font><color rgb="FF9A3412"/><b/></font></dxf>
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/></patternFill></fill><font><color rgb="FF166534"/><b/></font></dxf>
  </dxfs>
  <tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>
</styleSheet>
'@
}

function Get-CorePropsXml {
    $now = [datetime]::UtcNow.ToString("s") + "Z"
    return @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:creator>Codex</dc:creator>
  <cp:lastModifiedBy>Codex</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">$now</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">$now</dcterms:modified>
</cp:coreProperties>
"@
}

function Get-AppPropsXml {
    return @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Codex OpenXML PowerShell Builder</Application>
  <DocSecurity>0</DocSecurity>
  <ScaleCrop>false</ScaleCrop>
  <HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>4</vt:i4></vt:variant></vt:vector></HeadingPairs>
  <TitlesOfParts><vt:vector size="4" baseType="lpstr"><vt:lpstr>スタッフ設定</vt:lpstr><vt:lpstr>必要人数設定</vt:lpstr><vt:lpstr>シフト表</vt:lpstr><vt:lpstr>集計</vt:lpstr></vt:vector></TitlesOfParts>
  <Company></Company>
  <LinksUpToDate>false</LinksUpToDate>
  <SharedDoc>false</SharedDoc>
  <HyperlinksChanged>false</HyperlinksChanged>
  <AppVersion>16.0300</AppVersion>
</Properties>
'@
}

# ----------------------------------------------------------------------------
# Worksheet builders
# ----------------------------------------------------------------------------

# Sheet 1: staff settings (names, days off, available days/hours, monthly cap, notes)
function New-StaffSettingsSheet {
    $rows = New-Object System.Collections.Generic.List[string]
    $rows.Add((New-Row 1 @((New-Cell "A1" "スタッフ設定" 1))))
    $rows.Add((New-Row 2 @((New-Cell "A2" "スタッフ名・希望休・出勤可能曜日/時間帯などを自由入力してください。シフト表と集計はA5:A9のスタッフ名を参照します。" 3))))

    $headers = @("スタッフ名", "希望休", "出勤可能曜日", "出勤可能時間帯", "月間上限時間", "メモ")
    $cells = for ($i = 0; $i -lt $headers.Count; $i++) { New-Cell ("$(Get-ColName ($i + 1))4") $headers[$i] 2 }
    $rows.Add((New-Row 4 $cells))

    for ($i = 1; $i -le 5; $i++) {
        $r = 4 + $i
        $sample = @("スタッフ$i", "", "", "", "", "")
        $cells = for ($c = 1; $c -le 6; $c++) {
            $cellStyle = if ($c -eq 1) { 4 } else { $Style.Input }
            New-Cell ("$(Get-ColName $c)$r") $sample[$c - 1] $cellStyle
        }
        $rows.Add((New-Row $r $cells))
    }

    $cols = '<cols><col min="1" max="1" width="18" customWidth="1"/><col min="2" max="4" width="24" customWidth="1"/><col min="5" max="5" width="14" customWidth="1"/><col min="6" max="6" width="30" customWidth="1"/></cols>'
    return New-WorksheetXml "A1:F9" $cols $rows "" 4
}

# Sheet 2: required staffing per day/time-slot, with auto comparison against actual headcount
function New-RequiredStaffingSheet {
    $rows = New-Object System.Collections.Generic.List[string]
    $rows.Add((New-Row 1 @((New-Cell "A1" "必要人数設定" 1))))
    $rows.Add((New-Row 2 @(
        (New-Cell "A2" "月初日" 4),
        (New-Cell "B2" "'シフト表'!B2" $Style.Date "Formula"),
        (New-Cell "C2" "時間帯名は自由入力できます。自動比較には開始/終了/必要人数を入力してください。" 3)
    )))

    $headers = @("日付", "曜日", "時間帯", "開始", "終了", "必要人数", "メモ", "実出勤人数", "過不足", "判定")
    $cells = for ($i = 0; $i -lt $headers.Count; $i++) { New-Cell ("$(Get-ColName ($i + 1))4") $headers[$i] 2 }
    $rows.Add((New-Row 4 $cells))

    $slots = @(
        @{ Name = "早番"; Start = "09:00"; End = "13:00"; Need = 1 },
        @{ Name = "日勤"; Start = "13:00"; End = "18:00"; Need = 2 },
        @{ Name = "遅番"; Start = "18:00"; End = "22:00"; Need = 1 }
    )

    for ($d = 0; $d -lt 31; $d++) {
        for ($s = 0; $s -lt $slots.Count; $s++) {
            $r = 5 + ($d * $slots.Count) + $s
            $slot = $slots[$s]
            $cells = @(
                (New-Cell "A$r" "'シフト表'!`$B`$2+INT((ROW()-5)/3)" $Style.Date "Formula"),
                (New-Cell "B$r" "CHOOSE(WEEKDAY(A$r),`"日`",`"月`",`"火`",`"水`",`"木`",`"金`",`"土`")" 3 "Formula"),
                (New-Cell "C$r" $slot.Name $Style.Input),
                (New-Cell "D$r" (To-TimeNumber $slot.Start) $Style.Time "Number"),
                (New-Cell "E$r" (To-TimeNumber $slot.End) $Style.Time "Number"),
                (New-Cell "F$r" $slot.Need $Style.Input "Number"),
                (New-Cell "G$r" "" $Style.Input),
                (New-Cell "H$r" "IF(OR(`$D$r=`"`",`$E$r=`"`"),`"`",COUNTIFS('シフト表'!`$A`$6:`$A`$160,`$A$r,'シフト表'!`$D`$6:`$D`$160,`"<`"&`$E$r,'シフト表'!`$E`$6:`$E`$160,`">`"&`$D$r))" $Style.Formula "Formula"),
                (New-Cell "I$r" "IF(`$F$r=`"`",`"`",`$H$r-`$F$r)" $Style.Formula "Formula"),
                (New-Cell "J$r" "IF(`$F$r=`"`",`"`",IF(`$I$r<0,`"不足 `"&ABS(`$I$r)&`"名`",IF(`$I$r>0,`"超過 `"&`$I$r&`"名`",`"OK`")))" $Style.Formula "Formula")
            )
            $rows.Add((New-Row $r $cells))
        }
    }

    $cols = '<cols><col min="1" max="1" width="13" customWidth="1"/><col min="2" max="2" width="8" customWidth="1"/><col min="3" max="3" width="14" customWidth="1"/><col min="4" max="5" width="10" customWidth="1"/><col min="6" max="6" width="11" customWidth="1"/><col min="7" max="7" width="22" customWidth="1"/><col min="8" max="10" width="12" customWidth="1"/></cols>'
    $cf = '<conditionalFormatting sqref="I5:J97"><cfRule type="expression" dxfId="0" priority="1"><formula>$I5&lt;0</formula></cfRule><cfRule type="expression" dxfId="1" priority="2"><formula>$I5&gt;0</formula></cfRule><cfRule type="expression" dxfId="2" priority="3"><formula>$I5=0</formula></cfRule></conditionalFormatting>'
    return New-WorksheetXml "A1:J97" $cols $rows $cf 4
}

# Sheet 3: 31-day shift calendar/input table with daily headcount diagnostics
function New-ShiftCalendarSheet {
    param([datetime]$MonthStart)

    $rows = New-Object System.Collections.Generic.List[string]
    $rows.Add((New-Row 1 @((New-Cell "A1" "シフト表" 1))))
    $rows.Add((New-Row 2 @(
        (New-Cell "A2" "月初日" 4),
        (New-Cell "B2" (To-OADateNumber $MonthStart) $Style.Date "Number"),
        (New-Cell "C2" "B2を変更すると31日分の日付が更新されます。出勤/退勤/休憩は時刻で入力してください。" 3)
    )))

    $headers = @("日付", "曜日", "スタッフ名", "出勤時刻", "退勤時刻", "休憩", "勤務時間", "メモ", "日別出勤人数", "日別必要延べ人数", "日別差分", "日別判定", "時間帯不足数", "時間帯判定")
    $cells = for ($i = 0; $i -lt $headers.Count; $i++) { New-Cell ("$(Get-ColName ($i + 1))5") $headers[$i] 2 }
    $rows.Add((New-Row 5 $cells))

    $staffPerDay = 5
    for ($d = 0; $d -lt 31; $d++) {
        for ($st = 0; $st -lt $staffPerDay; $st++) {
            $r = 6 + ($d * $staffPerDay) + $st
            $cells = @(
                (New-Cell "A$r" "`$B`$2+INT((ROW()-6)/5)" $Style.Date "Formula"),
                (New-Cell "B$r" "CHOOSE(WEEKDAY(A$r),`"日`",`"月`",`"火`",`"水`",`"木`",`"金`",`"土`")" 3 "Formula"),
                (New-Cell "C$r" "INDEX('スタッフ設定'!`$A`$5:`$A`$9,MOD(ROW()-6,5)+1)" 4 "Formula"),
                (New-Cell "D$r" "" $Style.Time),
                (New-Cell "E$r" "" $Style.Time),
                (New-Cell "F$r" "" $Style.Time),
                (New-Cell "G$r" "IF(OR(D$r=`"`",E$r=`"`"),`"`",MAX(0,E$r-D$r)-IF(F$r=`"`",0,F$r))" $Style.Duration "Formula"),
                (New-Cell "H$r" "" $Style.Input),
                (New-Cell "I$r" "IF(COUNTIFS(`$A`$6:`$A`$160,A$r,`$D`$6:`$D`$160,`"<>`",`$E`$6:`$E`$160,`"<>`")=0,0,COUNTIFS(`$A`$6:`$A`$160,A$r,`$D`$6:`$D`$160,`"<>`",`$E`$6:`$E`$160,`"<>`"))" $Style.Formula "Formula"),
                (New-Cell "J$r" "SUMIFS('必要人数設定'!`$F`$5:`$F`$97,'必要人数設定'!`$A`$5:`$A`$97,A$r)" $Style.Formula "Formula"),
                (New-Cell "K$r" "I$r-J$r" $Style.Formula "Formula"),
                (New-Cell "L$r" "IF(K$r<0,`"不足 `"&ABS(K$r)&`"名`",IF(K$r>0,`"超過 `"&K$r&`"名`",`"OK`"))" $Style.Formula "Formula"),
                (New-Cell "M$r" "COUNTIFS('必要人数設定'!`$A`$5:`$A`$97,A$r,'必要人数設定'!`$I`$5:`$I`$97,`"<0`")" $Style.Formula "Formula"),
                (New-Cell "N$r" "IF(M$r>0,`"時間帯不足あり`",`"OK`")" $Style.Formula "Formula")
            )
            $rows.Add((New-Row $r $cells))
        }
    }

    $cols = '<cols><col min="1" max="1" width="13" customWidth="1"/><col min="2" max="2" width="8" customWidth="1"/><col min="3" max="3" width="14" customWidth="1"/><col min="4" max="6" width="10" customWidth="1"/><col min="7" max="7" width="11" customWidth="1"/><col min="8" max="8" width="20" customWidth="1"/><col min="9" max="14" width="13" customWidth="1"/></cols>'
    $cf = '<conditionalFormatting sqref="K6:N160"><cfRule type="expression" dxfId="0" priority="4"><formula>OR($K6&lt;0,$M6&gt;0)</formula></cfRule><cfRule type="expression" dxfId="1" priority="5"><formula>$K6&gt;0</formula></cfRule><cfRule type="expression" dxfId="2" priority="6"><formula>AND($K6=0,$M6=0)</formula></cfRule></conditionalFormatting>'
    return New-WorksheetXml "A1:N160" $cols $rows $cf 5
}

# Sheet 4: per-staff monthly summary (hours, days worked, average)
function New-SummarySheet {
    $rows = New-Object System.Collections.Generic.List[string]
    $rows.Add((New-Row 1 @((New-Cell "A1" "集計" 1))))
    $rows.Add((New-Row 2 @(
        (New-Cell "A2" "対象月" 4),
        (New-Cell "B2" "'シフト表'!B2" $Style.Date "Formula"),
        (New-Cell "D2" "時間帯不足数" 4),
        (New-Cell "E2" "COUNTIF('必要人数設定'!`$I`$5:`$I`$97,`"<0`")" $Style.Formula "Formula")
    )))

    $headers = @("スタッフ名", "月間勤務時間", "勤務日数", "平均勤務時間", "設定メモ")
    $cells = for ($i = 0; $i -lt $headers.Count; $i++) { New-Cell ("$(Get-ColName ($i + 1))4") $headers[$i] 2 }
    $rows.Add((New-Row 4 $cells))

    for ($i = 0; $i -lt 5; $i++) {
        $r = 5 + $i
        $src = 5 + $i
        $cells = @(
            (New-Cell "A$r" "'スタッフ設定'!A$src" 4 "Formula"),
            (New-Cell "B$r" "IF(A$r=`"`",`"`",SUMIFS('シフト表'!`$G`$6:`$G`$160,'シフト表'!`$C`$6:`$C`$160,A$r)*24)" $Style.Number "Formula"),
            (New-Cell "C$r" "IF(A$r=`"`",`"`",COUNTIFS('シフト表'!`$C`$6:`$C`$160,A$r,'シフト表'!`$D`$6:`$D`$160,`"<>`",'シフト表'!`$E`$6:`$E`$160,`"<>`"))" $Style.Formula "Formula"),
            (New-Cell "D$r" "IF(C$r=0,`"`",B$r/C$r)" $Style.Number "Formula"),
            (New-Cell "E$r" "IF(A$r=`"`",`"`",'スタッフ設定'!B$src&`" / `"&'スタッフ設定'!C$src&`" / `"&'スタッフ設定'!D$src)" 3 "Formula")
        )
        $rows.Add((New-Row $r $cells))
    }

    $rows.Add((New-Row 11 @(
        (New-Cell "A11" "全体合計" 4),
        (New-Cell "B11" "SUM(B5:B9)" $Style.Number "Formula"),
        (New-Cell "C11" "SUM(C5:C9)" $Style.Formula "Formula")
    )))

    $cols = '<cols><col min="1" max="1" width="16" customWidth="1"/><col min="2" max="4" width="15" customWidth="1"/><col min="5" max="5" width="45" customWidth="1"/></cols>'
    return New-WorksheetXml "A1:E11" $cols $rows "" 4
}

# ----------------------------------------------------------------------------
# Package assembly
# ----------------------------------------------------------------------------
function New-XlsxPackage {
    param(
        [string]$OutputFullPath,
        [hashtable]$Parts
    )

    $workDir = Join-Path ([System.IO.Path]::GetTempPath()) ("shift_schedule_openxml_" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Force -Path $workDir | Out-Null

    try {
        foreach ($entry in $Parts.GetEnumerator()) {
            Write-Verbose "Writing part: $($entry.Key)"
            Write-XmlFile $workDir $entry.Key $entry.Value
        }

        if (Test-Path -LiteralPath $OutputFullPath) {
            Remove-Item -LiteralPath $OutputFullPath -Force
        }

        Add-Type -AssemblyName System.IO.Compression
        Add-Type -AssemblyName System.IO.Compression.FileSystem

        $stream = [System.IO.File]::Open($OutputFullPath, [System.IO.FileMode]::CreateNew)
        try {
            $archive = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create, $false)
            try {
                Get-ChildItem -LiteralPath $workDir -Recurse -File | ForEach-Object {
                    $relative = $_.FullName.Substring($workDir.Length).TrimStart('\', '/') -replace '\\', '/'
                    Write-Verbose "Packing entry: $relative"
                    [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
                        $archive,
                        $_.FullName,
                        $relative,
                        [System.IO.Compression.CompressionLevel]::Optimal
                    ) | Out-Null
                }
            } finally {
                $archive.Dispose()
            }
        } finally {
            $stream.Dispose()
        }
    } finally {
        Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------
try {
    $outputFullPath = [System.IO.Path]::GetFullPath($OutputPath)
    $outputDir = Split-Path $outputFullPath -Parent
    New-Item -ItemType Directory -Force -Path $outputDir | Out-Null

    Write-Verbose "Building worksheet XML..."
    $sheet1 = New-StaffSettingsSheet
    $sheet2 = New-RequiredStaffingSheet
    $sheet3 = New-ShiftCalendarSheet -MonthStart $MonthStart
    $sheet4 = New-SummarySheet

    $parts = [ordered]@{
        "[Content_Types].xml"        = Get-ContentTypesXml
        "_rels\.rels"                = Get-RootRelsXml
        "docProps\core.xml"          = Get-CorePropsXml
        "docProps\app.xml"           = Get-AppPropsXml
        "xl\workbook.xml"            = Get-WorkbookXml
        "xl\_rels\workbook.xml.rels" = Get-WorkbookRelsXml
        "xl\styles.xml"              = Get-StylesXml
        "xl\worksheets\sheet1.xml"   = $sheet1
        "xl\worksheets\sheet2.xml"   = $sheet2
        "xl\worksheets\sheet3.xml"   = $sheet3
        "xl\worksheets\sheet4.xml"   = $sheet4
    }

    Write-Verbose "Validating generated XML parts..."
    foreach ($entry in $parts.GetEnumerator()) {
        Test-XmlPart -Name $entry.Key -Xml $entry.Value
    }

    Write-Verbose "Packaging XLSX to: $outputFullPath"
    New-XlsxPackage -OutputFullPath $outputFullPath -Parts $parts

    Write-Host "Created: $outputFullPath"
} catch {
    Write-Error "シフト表ブックの作成に失敗しました: $($_.Exception.Message)"
    throw
}
