# Windows PowerShell 5.1 (64-bit). Read the active assembly without saving the models.
$ErrorActionPreference = 'Stop'

function Export-PurchasePlan($Bom, [string]$Template, [string]$Destination) {
    $excel = $book = $sheet = $null
    $count = $Bom.Rows.Count
    $last = 3 + $count
    $end = [Math]::Max(500, $last)
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excel.EnableEvents = $false
        $excel.AutomationSecurity = 3
        $book = $excel.Workbooks.Open($Template, 0, $true)
        $sheet = $book.Worksheets.Item('气动元器件')
        $headers = $sheet.Range('A2:AD2').Value2
        $check = @{1='序号';2='存货类型';3='物料大类';4='物料小类';5='名称';6='规格型号/图号';
            7='品牌';8='默认供应商';9='数量';10='单位';12='价格';13='备注1';14='采购链接';
            15='备注3';16='重量';17='所属单元';30='采购金额（含税）'}
        foreach ($i in $check.Keys) {
            if ($headers[1,$i] -ne $check[$i]) { throw "采购模板第 $i 列表头不匹配，已停止导出。" }
        }
        if ($sheet.Range('L40').Formula -ne '=SUM(L4:L39)' -or $sheet.Range('AD1').Formula -ne '=SUM(AD4:AD302)') {
            throw '采购模板合计位置已变更，请先核对模板。'
        }
        # Keep the supplied workbook intact. Move the subtotal outside the data on the copy.
        [void]$sheet.Range('L39').Copy($sheet.Range('L40'))
        $sheet.Range('L1').Formula = "=SUM(L4:L$end)"
        $sheet.Range('AD1').Formula = "=SUM(AD4:AD$end)"
        if ($last -gt 500) {
            [void]$sheet.Range('A500:AW500').Copy($sheet.Range("A501:AW$last"))
        }

        $items = New-Object 'object[,]' $count,10
        $extra = New-Object 'object[,]' $count,5
        $missing = 0
        for ($i=0; $i -lt $count; $i++) {
            $row = $Bom.Rows[$i]
            $p = $row.Fields
            $name = $p['零件名']
            if (!$name) { $name = [IO.Path]::GetFileNameWithoutExtension($row.File) }
            $spec = $p['规格/型号']
            $drawing = $p['图号']
            $id = if ($p['零件类型'] -eq '外购件' -and $spec) { $spec } elseif ($drawing) { $drawing } else { $spec }
            if (!$id -or !$p['零件名']) { $missing++ }
            $items[$i,0] = [double]($i+1)
            $items[$i,1] = $p['存货类型']
            $items[$i,2] = $p['物料大类']
            $items[$i,3] = $p['物料小类']
            $items[$i,4] = $name
            $items[$i,5] = $id
            $items[$i,6] = $p['品牌']
            $items[$i,7] = $p['供应商']
            $items[$i,8] = [double]$row.Count
            $items[$i,9] = $p['单位']
            $extra[$i,0] = $p['备注']
            $extra[$i,1] = $p['采购链接']
            $extra[$i,2] = $row.Config
            if ($p['重量']) {
                $weight = 0.0
                if (![double]::TryParse($p['重量'], [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::CurrentCulture, [ref]$weight)) {
                    throw "请用纯数字填写重量，或留空。零件 $name，配置 $($row.Config)"
                }
                $extra[$i,3] = $weight
            }
            $extra[$i,4] = $p['所属单元']
        }

        # Treat model strings as literal text, preserving leading zeros in part codes.
        $sheet.Range("B4:H$last").NumberFormat = '@'
        $sheet.Range("J4:J$last").NumberFormat = '@'
        $sheet.Range("M4:O$last").NumberFormat = '@'
        $sheet.Range("Q4:Q$last").NumberFormat = '@'
        $sheet.Range("A4:J$last").Value2 = $items
        $sheet.Range("M4:Q$last").Value2 = $extra
        if ($sheet.Range("A4:J$last").HasFormula -ne $false -or $sheet.Range("M4:Q$last").HasFormula -ne $false) {
            throw '发现非预期公式，已取消导出。'
        }
        $sheet.Columns.Item('B').ColumnWidth = 16
        $sheet.Columns.Item('C').ColumnWidth = 22
        $sheet.Columns.Item('O').ColumnWidth = 18
        $sheet.Columns.Item('Q').ColumnWidth = 16
        $sheet.Range("B4:H$last").WrapText = $true
        $sheet.Range("M4:Q$last").WrapText = $true
        [void]$sheet.Range("A4:Q$last").EntireRow.AutoFit()
        [void]$sheet.Calculate()
        if (Test-Path -LiteralPath $Destination) { throw "目标已存在，请稍后重试。$Destination" }
        $book.SaveCopyAs($Destination)
        if ($missing) { Write-Warning "$missing 行缺少零件名、图号或规格，请核对名称和规格型号/图号。" }
    }
    finally {
        if ($book) { $book.Close($false) }
        if ($excel) { $excel.Quit() }
        foreach ($obj in @($sheet, $book, $excel)) {
            if ($null -ne $obj) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($obj) }
        }
    }
}

$clsid = (Get-Item 'Registry::HKEY_CLASSES_ROOT\SldWorks.Application\CLSID').GetValue('')
$server = (Get-Item "Registry::HKEY_CLASSES_ROOT\CLSID\$clsid\LocalServer32").GetValue('')
$dll = Join-Path (Split-Path $server.Trim('"')) 'SolidWorks.Interop.sldworks.dll'
[void][Reflection.Assembly]::LoadFrom($dll)
$code = Get-Content -Raw -Encoding UTF8 -LiteralPath (Join-Path $PSScriptRoot 'C12_BOM.cs')
Add-Type -TypeDefinition $code -ReferencedAssemblies $dll,System.Core.dll,System.dll
$bom = [C12Bom]::ReadActive()
$template = Join-Path (Split-Path $PSScriptRoot) 'BOM\采购计划表.xlsx'
$base = [IO.Path]::GetFileNameWithoutExtension($bom.AssemblyPath)
$output = Join-Path (Split-Path -LiteralPath $bom.AssemblyPath) ("${base}_采购计划表_{0}.xlsx" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
Write-Host "装配体 $($bom.AssemblyPath)    配置 $($bom.Configuration)"
Export-PurchasePlan $bom $template $output
Write-Host "已导出 $($bom.Rows.Count) 行至 $output"
