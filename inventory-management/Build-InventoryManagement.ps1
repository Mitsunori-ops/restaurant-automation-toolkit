param(
    [string]$OutputPath = (Join-Path $PSScriptRoot "outputs\inventory_management.xlsx")
)

$ErrorActionPreference = "Stop"

# ----------------------------------------------------------------------------
# Style indices (must match cellXfs order in Get-StylesXml)
# ----------------------------------------------------------------------------
$Style = @{
    Title         = 1
    Header        = 2
    Note          = 3
    InputText     = 4
    InputNumber   = 5
    InputDate     = 6
    FormulaText   = 7
    FormulaNumber = 8
    FormulaDate   = 9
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
    <sheet name="在庫一覧" sheetId="1" r:id="rId1"/>
    <sheet name="入出庫記録" sheetId="2" r:id="rId2"/>
    <sheet name="設定" sheetId="3" r:id="rId3"/>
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
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
'@
}

function Get-StylesXml {
    return @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="yyyy/m/d"/>
    <numFmt numFmtId="165" formatCode="0"/>
  </numFmts>
  <fonts count="3">
    <font><sz val="10"/><color rgb="FF111827"/><name val="Arial"/></font>
    <font><b/><sz val="14"/><color rgb="FFFFFFFF"/><name val="Arial"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font>
  </fonts>
  <fills count="6">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF0F766E"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF2563EB"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFF7CC"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE0F2FE"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border><left style="thin"><color rgb="FFD1D5DB"/></left><right style="thin"><color rgb="FFD1D5DB"/></right><top style="thin"><color rgb="FFD1D5DB"/></top><bottom style="thin"><color rgb="FFD1D5DB"/></bottom><diagonal/></border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="10">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="165" fontId="0" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="165" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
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
  <dc:creator>Claude Code</dc:creator>
  <cp:lastModifiedBy>Claude Code</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">$now</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">$now</dcterms:modified>
</cp:coreProperties>
"@
}

function Get-AppPropsXml {
    return @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>OpenXML PowerShell Builder</Application>
  <DocSecurity>0</DocSecurity>
  <ScaleCrop>false</ScaleCrop>
  <HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>3</vt:i4></vt:variant></vt:vector></HeadingPairs>
  <TitlesOfParts><vt:vector size="3" baseType="lpstr"><vt:lpstr>在庫一覧</vt:lpstr><vt:lpstr>入出庫記録</vt:lpstr><vt:lpstr>設定</vt:lpstr></vt:vector></TitlesOfParts>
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

# Sample food items for the inventory list (code, name, category, unit, initial stock, reorder point, reorder qty)
$script:InventoryItems = @(
    @{ Code = "F001"; Name = "鶏もも肉";   Category = "肉類";   Unit = "kg"; Initial = 10; ReorderPoint = 5; ReorderQty = 10 },
    @{ Code = "F002"; Name = "豚バラ肉";   Category = "肉類";   Unit = "kg"; Initial = 8;  ReorderPoint = 4; ReorderQty = 8 },
    @{ Code = "F003"; Name = "牛切れ肉";   Category = "肉類";   Unit = "kg"; Initial = 6;  ReorderPoint = 3; ReorderQty = 6 },
    @{ Code = "F004"; Name = "玉ねぎ";     Category = "野菜";   Unit = "個"; Initial = 30; ReorderPoint = 10; ReorderQty = 20 },
    @{ Code = "F005"; Name = "人参";       Category = "野菜";   Unit = "本"; Initial = 20; ReorderPoint = 8; ReorderQty = 15 },
    @{ Code = "F006"; Name = "じゃがいも"; Category = "野菜";   Unit = "個"; Initial = 25; ReorderPoint = 10; ReorderQty = 20 },
    @{ Code = "F007"; Name = "キャベツ";   Category = "野菜";   Unit = "個"; Initial = 10; ReorderPoint = 4; ReorderQty = 8 },
    @{ Code = "F008"; Name = "トマト";     Category = "野菜";   Unit = "個"; Initial = 15; ReorderPoint = 6; ReorderQty = 12 },
    @{ Code = "F009"; Name = "米";         Category = "穀物";   Unit = "kg"; Initial = 20; ReorderPoint = 5; ReorderQty = 15 },
    @{ Code = "F010"; Name = "小麦粉";     Category = "穀物";   Unit = "kg"; Initial = 10; ReorderPoint = 3; ReorderQty = 5 },
    @{ Code = "F011"; Name = "パン粉";     Category = "穀物";   Unit = "kg"; Initial = 5;  ReorderPoint = 2; ReorderQty = 5 },
    @{ Code = "F012"; Name = "卵";         Category = "その他"; Unit = "個"; Initial = 60; ReorderPoint = 20; ReorderQty = 40 },
    @{ Code = "F013"; Name = "牛乳";       Category = "乳製品"; Unit = "L";  Initial = 10; ReorderPoint = 4; ReorderQty = 8 },
    @{ Code = "F014"; Name = "チーズ";     Category = "乳製品"; Unit = "kg"; Initial = 4;  ReorderPoint = 2; ReorderQty = 4 },
    @{ Code = "F015"; Name = "バター";     Category = "乳製品"; Unit = "kg"; Initial = 3;  ReorderPoint = 1; ReorderQty = 2 },
    @{ Code = "F016"; Name = "醤油";       Category = "調味料"; Unit = "L";  Initial = 6;  ReorderPoint = 2; ReorderQty = 4 },
    @{ Code = "F017"; Name = "みりん";     Category = "調味料"; Unit = "L";  Initial = 4;  ReorderPoint = 1; ReorderQty = 2 },
    @{ Code = "F018"; Name = "味噌";       Category = "調味料"; Unit = "kg"; Initial = 4;  ReorderPoint = 1; ReorderQty = 2 },
    @{ Code = "F019"; Name = "食用油";     Category = "調味料"; Unit = "L";  Initial = 6;  ReorderPoint = 2; ReorderQty = 4 },
    @{ Code = "F020"; Name = "砂糖";       Category = "調味料"; Unit = "kg"; Initial = 4;  ReorderPoint = 1; ReorderQty = 2 }
)
$script:InventoryDataFirstRow = 5
$script:InventoryDataLastRow = $script:InventoryDataFirstRow + $script:InventoryItems.Count - 1
$script:MovementDataFirstRow = 5
$script:MovementDataLastRow = 104

# Sheet 1: inventory list with current stock, reorder, and expiry alerts
function New-InventorySheet {
    $rows = New-Object System.Collections.Generic.List[string]
    $rows.Add((New-Row 1 @((New-Cell "A1" "在庫一覧" $Style.Title))))
    $rows.Add((New-Row 2 @((New-Cell "A2" "現在庫数・発注判定・期限判定は自動計算されます（入出庫記録・設定シートを参照）。賞味期限は必要に応じて入力してください。" $Style.Note))))

    $headers = @("食材コード", "食材名", "カテゴリ", "単位", "初期在庫数", "入庫合計", "出庫合計", "現在庫数", "発注点", "発注量", "発注判定", "賞味期限", "期限判定", "メモ")
    $cells = for ($i = 0; $i -lt $headers.Count; $i++) { New-Cell ("$(Get-ColName ($i + 1))4") $headers[$i] $Style.Header }
    $rows.Add((New-Row 4 $cells))

    foreach ($item in $script:InventoryItems) {
        $r = $script:InventoryDataFirstRow + ([array]::IndexOf($script:InventoryItems, $item))
        $cells = @(
            (New-Cell "A$r" $item.Code $Style.InputText),
            (New-Cell "B$r" $item.Name $Style.InputText),
            (New-Cell "C$r" $item.Category $Style.InputText),
            (New-Cell "D$r" $item.Unit $Style.InputText),
            (New-Cell "E$r" $item.Initial $Style.InputNumber "Number"),
            (New-Cell "F$r" "IF(`$A$r=`"`",`"`",SUMIFS('入出庫記録'!`$E`$$($script:MovementDataFirstRow):`$E`$$($script:MovementDataLastRow),'入出庫記録'!`$B`$$($script:MovementDataFirstRow):`$B`$$($script:MovementDataLastRow),`$A$r,'入出庫記録'!`$D`$$($script:MovementDataFirstRow):`$D`$$($script:MovementDataLastRow),`"入庫`"))" $Style.FormulaNumber "Formula"),
            (New-Cell "G$r" "IF(`$A$r=`"`",`"`",SUMIFS('入出庫記録'!`$E`$$($script:MovementDataFirstRow):`$E`$$($script:MovementDataLastRow),'入出庫記録'!`$B`$$($script:MovementDataFirstRow):`$B`$$($script:MovementDataLastRow),`$A$r,'入出庫記録'!`$D`$$($script:MovementDataFirstRow):`$D`$$($script:MovementDataLastRow),`"出庫`"))" $Style.FormulaNumber "Formula"),
            (New-Cell "H$r" "IF(`$A$r=`"`",`"`",E$r+F$r-G$r)" $Style.FormulaNumber "Formula"),
            (New-Cell "I$r" $item.ReorderPoint $Style.InputNumber "Number"),
            (New-Cell "J$r" $item.ReorderQty $Style.InputNumber "Number"),
            (New-Cell "K$r" "IF(`$A$r=`"`",`"`",IF(H$r<=I$r,`"要発注`",`"OK`"))" $Style.FormulaText "Formula"),
            (New-Cell "L$r" "" $Style.InputDate),
            (New-Cell "M$r" "IF(OR(`$A$r=`"`",L$r=`"`"),`"`",IF(L$r<TODAY(),`"期限切れ`",IF(L$r<=TODAY()+設定!`$B`$2,`"期限間近`",`"OK`")))" $Style.FormulaText "Formula"),
            (New-Cell "N$r" "" $Style.InputText)
        )
        $rows.Add((New-Row $r $cells))
    }

    $cols = '<cols><col min="1" max="1" width="11" customWidth="1"/><col min="2" max="2" width="14" customWidth="1"/><col min="3" max="3" width="11" customWidth="1"/><col min="4" max="4" width="8" customWidth="1"/><col min="5" max="10" width="10" customWidth="1"/><col min="11" max="11" width="11" customWidth="1"/><col min="12" max="12" width="12" customWidth="1"/><col min="13" max="13" width="11" customWidth="1"/><col min="14" max="14" width="24" customWidth="1"/></cols>'
    $cf = "<conditionalFormatting sqref=`"K$($script:InventoryDataFirstRow):K$($script:InventoryDataLastRow)`"><cfRule type=`"expression`" dxfId=`"0`" priority=`"1`"><formula>`$K$($script:InventoryDataFirstRow)=`"要発注`"</formula></cfRule></conditionalFormatting>" +
          "<conditionalFormatting sqref=`"M$($script:InventoryDataFirstRow):M$($script:InventoryDataLastRow)`"><cfRule type=`"expression`" dxfId=`"0`" priority=`"2`"><formula>`$M$($script:InventoryDataFirstRow)=`"期限切れ`"</formula></cfRule><cfRule type=`"expression`" dxfId=`"1`" priority=`"3`"><formula>`$M$($script:InventoryDataFirstRow)=`"期限間近`"</formula></cfRule><cfRule type=`"expression`" dxfId=`"2`" priority=`"4`"><formula>`$M$($script:InventoryDataFirstRow)=`"OK`"</formula></cfRule></conditionalFormatting>"
    return New-WorksheetXml "A1:N$($script:InventoryDataLastRow)" $cols $rows $cf 4
}

# Sheet 2: stock movement log (入庫/出庫) feeding the inventory totals
function New-MovementLogSheet {
    $rows = New-Object System.Collections.Generic.List[string]
    $rows.Add((New-Row 1 @((New-Cell "A1" "入出庫記録" $Style.Title))))
    $rows.Add((New-Row 2 @((New-Cell "A2" "食材コードを入力すると食材名が自動表示されます。区分は「入庫」または「出庫」を選択してください。" $Style.Note))))

    $headers = @("日付", "食材コード", "食材名", "区分", "数量", "担当者", "メモ")
    $cells = for ($i = 0; $i -lt $headers.Count; $i++) { New-Cell ("$(Get-ColName ($i + 1))4") $headers[$i] $Style.Header }
    $rows.Add((New-Row 4 $cells))

    for ($r = $script:MovementDataFirstRow; $r -le $script:MovementDataLastRow; $r++) {
        $cells = @(
            (New-Cell "A$r" "" $Style.InputDate),
            (New-Cell "B$r" "" $Style.InputText),
            (New-Cell "C$r" "IF(`$B$r=`"`",`"`",IFERROR(VLOOKUP(`$B$r,'在庫一覧'!`$A`$$($script:InventoryDataFirstRow):`$B`$$($script:InventoryDataLastRow),2,FALSE),`"未登録`"))" $Style.FormulaText "Formula"),
            (New-Cell "D$r" "" $Style.InputText),
            (New-Cell "E$r" "" $Style.InputNumber "Number"),
            (New-Cell "F$r" "" $Style.InputText),
            (New-Cell "G$r" "" $Style.InputText)
        )
        $rows.Add((New-Row $r $cells))
    }

    $cols = '<cols><col min="1" max="1" width="12" customWidth="1"/><col min="2" max="2" width="12" customWidth="1"/><col min="3" max="3" width="16" customWidth="1"/><col min="4" max="4" width="8" customWidth="1"/><col min="5" max="5" width="8" customWidth="1"/><col min="6" max="6" width="12" customWidth="1"/><col min="7" max="7" width="24" customWidth="1"/></cols>'
    $dv = "<dataValidations count=`"1`"><dataValidation type=`"list`" allowBlank=`"1`" showInputMessage=`"1`" showErrorMessage=`"1`" sqref=`"D$($script:MovementDataFirstRow):D$($script:MovementDataLastRow)`"><formula1>`"入庫,出庫`"</formula1></dataValidation></dataValidations>"
    return New-WorksheetXml "A1:G$($script:MovementDataLastRow)" $cols $rows $dv 4
}

# Sheet 3: settings (expiry alert threshold)
function New-SettingsSheet {
    $rows = New-Object System.Collections.Generic.List[string]
    $rows.Add((New-Row 1 @(
        (New-Cell "A1" "設定項目" $Style.Header),
        (New-Cell "B1" "値" $Style.Header),
        (New-Cell "C1" "説明" $Style.Header)
    )))
    $rows.Add((New-Row 2 @(
        (New-Cell "A2" "賞味期限アラート日数" $Style.InputText),
        (New-Cell "B2" 3 $Style.InputNumber "Number"),
        (New-Cell "C2" "賞味期限までの残り日数がこの値以下になると「期限間近」と表示します。" $Style.InputText)
    )))

    $cols = '<cols><col min="1" max="1" width="22" customWidth="1"/><col min="2" max="2" width="10" customWidth="1"/><col min="3" max="3" width="56" customWidth="1"/></cols>'
    return New-WorksheetXml "A1:C2" $cols $rows "" 1
}

# ----------------------------------------------------------------------------
# Package assembly
# ----------------------------------------------------------------------------
function New-XlsxPackage {
    param(
        [string]$OutputFullPath,
        [hashtable]$Parts
    )

    $workDir = Join-Path ([System.IO.Path]::GetTempPath()) ("inventory_openxml_" + [guid]::NewGuid().ToString("N"))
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
    $sheet1 = New-InventorySheet
    $sheet2 = New-MovementLogSheet
    $sheet3 = New-SettingsSheet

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
    }

    Write-Verbose "Validating generated XML parts..."
    foreach ($entry in $parts.GetEnumerator()) {
        Test-XmlPart -Name $entry.Key -Xml $entry.Value
    }

    Write-Verbose "Packaging XLSX to: $outputFullPath"
    New-XlsxPackage -OutputFullPath $outputFullPath -Parts $parts

    Write-Host "Created: $outputFullPath"
} catch {
    Write-Error "在庫管理ブックの作成に失敗しました: $($_.Exception.Message)"
    throw
}
