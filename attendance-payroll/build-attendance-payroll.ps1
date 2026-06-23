param(
    [string]$OutputPath = (Join-Path $PSScriptRoot "outputs\attendance_payroll_google_sheets.xlsx")
)

$ErrorActionPreference = "Stop"

# ----------------------------------------------------------------------------
# Style indices (must match cellXfs order in Get-StylesXml)
# ----------------------------------------------------------------------------
$Style = @{
    Header      = 1
    Date        = 2
    TimeInput   = 3
    BreakInput  = 4
    Hours       = 5
    Yen         = 6
    SectionHead = 7
    Plain       = 8
    SettingDate = 9
}

# ----------------------------------------------------------------------------
# Generic OpenXML helpers
# ----------------------------------------------------------------------------
function Write-Utf8NoBom {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Content
    )
    $dir = Split-Path $Path -Parent
    New-Item -ItemType Directory -Force -Path $dir | Out-Null
    $encoding = [System.Text.UTF8Encoding]::new($false)
    [System.IO.File]::WriteAllText($Path, $Content, $encoding)
}

function Escape-Xml {
    param([AllowNull()][object]$Value)
    if ($null -eq $Value) { return "" }
    return [System.Security.SecurityElement]::Escape([string]$Value)
}

function CellRef {
    param([int]$Col, [int]$Row)
    $name = ""
    $n = $Col
    while ($n -gt 0) {
        $r = ($n - 1) % 26
        $name = [char](65 + $r) + $name
        $n = [math]::Floor(($n - 1) / 26)
    }
    return "$name$Row"
}

function InlineCell {
    param([int]$Col, [int]$Row, [string]$Text, [int]$Style = 0)
    $ref = CellRef $Col $Row
    $safe = Escape-Xml $Text
    return "<c r=`"$ref`" t=`"inlineStr`" s=`"$Style`"><is><t>$safe</t></is></c>"
}

function NumberCell {
    param([int]$Col, [int]$Row, [double]$Number, [int]$Style = 0)
    $ref = CellRef $Col $Row
    $value = $Number.ToString([System.Globalization.CultureInfo]::InvariantCulture)
    return "<c r=`"$ref`" s=`"$Style`"><v>$value</v></c>"
}

function FormulaCell {
    param([int]$Col, [int]$Row, [string]$Formula, [int]$Style = 0)
    $ref = CellRef $Col $Row
    $safe = Escape-Xml $Formula
    return "<c r=`"$ref`" s=`"$Style`"><f>$safe</f></c>"
}

function EmptyCell {
    param([int]$Col, [int]$Row, [int]$Style = 0)
    $ref = CellRef $Col $Row
    return "<c r=`"$ref`" s=`"$Style`"/>"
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

# ----------------------------------------------------------------------------
# Static package parts (content types / relationships / workbook / styles)
# ----------------------------------------------------------------------------
function Get-ContentTypesXml {
    return @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>
'@
}

function Get-RootRelsXml {
    return @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
'@
}

function Get-WorkbookXml {
    return @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <bookViews><workbookView activeTab="0"/></bookViews>
  <sheets>
    <sheet name="勤怠入力" sheetId="1" r:id="rId1"/>
    <sheet name="設定" sheetId="2" r:id="rId2"/>
  </sheets>
  <calcPr calcMode="auto"/>
</workbook>
'@
}

function Get-WorkbookRelsXml {
    return @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
'@
}

function Get-StylesXml {
    return @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="5">
    <numFmt numFmtId="164" formatCode="yyyy-mm-dd"/>
    <numFmt numFmtId="165" formatCode="h:mm"/>
    <numFmt numFmtId="166" formatCode="0.00"/>
    <numFmt numFmtId="167" formatCode="¥#,##0"/>
    <numFmt numFmtId="168" formatCode="0"/>
  </numFmts>
  <fonts count="3">
    <font><sz val="10"/><color rgb="FF000000"/><name val="Arial"/></font>
    <font><b/><sz val="10"/><color rgb="FF000000"/><name val="Arial"/></font>
    <font><b/><sz val="12"/><color rgb="FF000000"/><name val="Arial"/></font>
  </fonts>
  <fills count="5">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEFEFEF"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFF7CC"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE8F0FE"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border><left style="thin"><color rgb="FFD9D9D9"/></left><right style="thin"><color rgb="FFD9D9D9"/></right><top style="thin"><color rgb="FFD9D9D9"/></top><bottom style="thin"><color rgb="FFD9D9D9"/></bottom><diagonal/></border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="10">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="165" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="168" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="167" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="2" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
    <xf numFmtId="164" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1"/>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>
'@
}

# ----------------------------------------------------------------------------
# Worksheet builders
# ----------------------------------------------------------------------------

# Sheet 1: daily attendance input (31 days) with hours/overtime/pay formulas
function New-AttendanceSheet {
    $rows = New-Object System.Collections.Generic.List[string]

    $rows.Add(
        "<row r=`"1`" ht=`"24`" customHeight=`"1`">" +
        (InlineCell 1 1 "日付" $Style.Header) +
        (InlineCell 2 1 "曜日" $Style.Header) +
        (InlineCell 3 1 "出勤時刻" $Style.Header) +
        (InlineCell 4 1 "退勤時刻" $Style.Header) +
        (InlineCell 5 1 "休憩時間(分)" $Style.Header) +
        (InlineCell 6 1 "実働時間" $Style.Header) +
        (InlineCell 7 1 "所定内時間" $Style.Header) +
        (InlineCell 8 1 "残業時間" $Style.Header) +
        (InlineCell 9 1 "日給" $Style.Header) +
        (InlineCell 10 1 "備考" $Style.Header) +
        "</row>"
    )

    for ($r = 2; $r -le 32; $r++) {
        $i = $r - 1
        $cells = @(
            (FormulaCell 1 $r "IF(ROW(A$i)<=DAY(EOMONTH('設定'!`$B`$2,0)),'設定'!`$B`$2+ROW(A$i)-1,`"`")" $Style.Date),
            (FormulaCell 2 $r "IF(A$r=`"`",`"`",TEXT(A$r,`"ddd`"))" $Style.Plain),
            (EmptyCell 3 $r $Style.TimeInput),
            (EmptyCell 4 $r $Style.TimeInput),
            (EmptyCell 5 $r $Style.BreakInput),
            (FormulaCell 6 $r "IF(OR(C$r=`"`",D$r=`"`"),`"`",MAX(0,MOD(D$r-C$r,1)*24-E$r/60))" $Style.Hours),
            (FormulaCell 7 $r "IF(F$r=`"`",`"`",MIN(F$r,'設定'!`$B`$4))" $Style.Hours),
            (FormulaCell 8 $r "IF(F$r=`"`",`"`",MAX(0,F$r-'設定'!`$B`$4))" $Style.Hours),
            (FormulaCell 9 $r "IF(F$r=`"`",`"`",G$r*'設定'!`$B`$3+H$r*'設定'!`$B`$3*'設定'!`$B`$6)" $Style.Yen),
            (EmptyCell 10 $r $Style.Plain)
        )
        $rows.Add("<row r=`"$r`">" + ($cells -join "") + "</row>")
    }

    $rows.Add(
        "<row r=`"34`" ht=`"24`" customHeight=`"1`">" +
        (InlineCell 1 34 "月合計" $Style.SectionHead) +
        (InlineCell 2 34 "" $Style.SectionHead) +
        (InlineCell 3 34 "" $Style.SectionHead) +
        (InlineCell 4 34 "" $Style.SectionHead) +
        (InlineCell 5 34 "" $Style.SectionHead) +
        (FormulaCell 6 34 "SUM(F2:F32)" $Style.Hours) +
        (FormulaCell 7 34 "SUM(G2:G32)" $Style.Hours) +
        (FormulaCell 8 34 "SUM(H2:H32)" $Style.Hours) +
        (FormulaCell 9 34 "SUM(I2:I32)" $Style.Yen) +
        "</row>"
    )
    $rows.Add(
        "<row r=`"35`">" +
        (InlineCell 1 35 "勤務日数" $Style.Plain) +
        (FormulaCell 2 35 "COUNTIF(F2:F32,`">0`")" $Style.Hours) +
        (InlineCell 3 35 "月合計給与" $Style.Plain) +
        (FormulaCell 4 35 "I34" $Style.Yen) +
        "</row>"
    )

    return @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  <cols>
    <col min="1" max="1" width="13" customWidth="1"/>
    <col min="2" max="2" width="8" customWidth="1"/>
    <col min="3" max="4" width="11" customWidth="1"/>
    <col min="5" max="5" width="14" customWidth="1"/>
    <col min="6" max="8" width="12" customWidth="1"/>
    <col min="9" max="9" width="14" customWidth="1"/>
    <col min="10" max="10" width="18" customWidth="1"/>
  </cols>
  <sheetData>
    $($rows -join "`n    ")
  </sheetData>
  <autoFilter ref="A1:J32"/>
</worksheet>
"@
}

# Sheet 2: pay settings (target month, hourly wage, standard hours, cutoff day, OT multiplier)
function New-SettingsSheet {
    $rows = New-Object System.Collections.Generic.List[string]

    $rows.Add(
        "<row r=`"1`">" +
        (InlineCell 1 1 "設定項目" $Style.Header) +
        (InlineCell 2 1 "値" $Style.Header) +
        (InlineCell 3 1 "説明" $Style.Header) +
        "</row>"
    )

    $settings = @(
        @{ Label = "対象月（1日）"; Value = 46184.0; Note = "この月の1日を入力。勤怠入力の日付が自動展開されます。"; Style = $Style.SettingDate },
        @{ Label = "時給";          Value = 1200.0;  Note = "通常時給。必要に応じて変更してください。";              Style = $Style.Yen },
        @{ Label = "所定労働時間";   Value = 8.0;     Note = "1日あたりの所定労働時間。";                          Style = $Style.Hours },
        @{ Label = "締め日";        Value = 31.0;    Note = "31は末日締めとして扱う想定です。";                    Style = $Style.Hours },
        @{ Label = "残業割増率";     Value = 1.25;    Note = "残業代は通常時給の1.25倍。";                          Style = $Style.Hours }
    )
    for ($i = 0; $i -lt $settings.Count; $i++) {
        $r = $i + 2
        $row = $settings[$i]
        $rows.Add(
            "<row r=`"$r`">" +
            (InlineCell 1 $r $row.Label $Style.Plain) +
            (NumberCell 2 $r $row.Value $row.Style) +
            (InlineCell 3 $r $row.Note $Style.Plain) +
            "</row>"
        )
    }

    $rows.Add(
        "<row r=`"8`">" +
        (InlineCell 1 8 "締め期間開始" $Style.Plain) +
        (FormulaCell 2 8 "IF(B5=31,DATE(YEAR(B2),MONTH(B2),1),DATE(YEAR(EDATE(B2,-1)),MONTH(EDATE(B2,-1)),B5+1))" $Style.Date) +
        (InlineCell 3 8 "締め日から算出した参考値。" $Style.Plain) +
        "</row>"
    )
    $rows.Add(
        "<row r=`"9`">" +
        (InlineCell 1 9 "締め期間終了" $Style.Plain) +
        (FormulaCell 2 9 "IF(B5=31,EOMONTH(B2,0),DATE(YEAR(B2),MONTH(B2),B5))" $Style.Date) +
        (InlineCell 3 9 "勤怠入力は対象月の31行テンプレートです。" $Style.Plain) +
        "</row>"
    )

    return @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  <cols>
    <col min="1" max="1" width="20" customWidth="1"/>
    <col min="2" max="2" width="16" customWidth="1"/>
    <col min="3" max="3" width="56" customWidth="1"/>
  </cols>
  <sheetData>
    $($rows -join "`n    ")
  </sheetData>
</worksheet>
"@
}

# ----------------------------------------------------------------------------
# Package assembly
# ----------------------------------------------------------------------------
function New-XlsxPackage {
    param(
        [string]$OutputFullPath,
        [hashtable]$Parts
    )

    $workDir = Join-Path ([System.IO.Path]::GetTempPath()) ("attendance_payroll_openxml_" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Force -Path $workDir | Out-Null

    try {
        foreach ($entry in $Parts.GetEnumerator()) {
            Write-Verbose "Writing part: $($entry.Key)"
            Write-Utf8NoBom (Join-Path $workDir $entry.Key) $entry.Value
        }

        if (Test-Path -LiteralPath $OutputFullPath) {
            Remove-Item -LiteralPath $OutputFullPath -Force
        }

        Add-Type -AssemblyName System.IO.Compression.FileSystem
        [System.IO.Compression.ZipFile]::CreateFromDirectory($workDir, $OutputFullPath)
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
    $sheet1 = New-AttendanceSheet
    $sheet2 = New-SettingsSheet

    $parts = [ordered]@{
        "[Content_Types].xml"        = Get-ContentTypesXml
        "_rels\.rels"                = Get-RootRelsXml
        "xl\workbook.xml"            = Get-WorkbookXml
        "xl\_rels\workbook.xml.rels" = Get-WorkbookRelsXml
        "xl\styles.xml"              = Get-StylesXml
        "xl\worksheets\sheet1.xml"   = $sheet1
        "xl\worksheets\sheet2.xml"   = $sheet2
    }

    Write-Verbose "Validating generated XML parts..."
    foreach ($entry in $parts.GetEnumerator()) {
        Test-XmlPart -Name $entry.Key -Xml $entry.Value
    }

    Write-Verbose "Packaging XLSX to: $outputFullPath"
    New-XlsxPackage -OutputFullPath $outputFullPath -Parts $parts

    Write-Output $outputFullPath
} catch {
    Write-Error "勤怠・給与ブックの作成に失敗しました: $($_.Exception.Message)"
    throw
}
