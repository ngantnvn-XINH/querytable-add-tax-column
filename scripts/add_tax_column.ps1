# Them cot tinh toan (mac dinh: Thue) vao cac sheet queryTable cua .xlsx bang Excel COM.
# Excel tu cap nhat queryTable/tableColumn/calcChain/autoFilter. File goc khong bi sua.
# Config: sua mang $cfg ben duoi theo du an moi (sheet, che do chan cot, vi tri cot).
$Src    = 'D:\2026\MANY\HOA DON DT MANY.xlsx'
$OutDir = 'D:\2026\MANY\output'
$ts     = Get-Date -Format 'yyyyMMdd_HHmmss'
$Dst    = Join-Path $OutDir ($ts + '_HOA DON DT MANY.xlsx')
$NewHeader = 'Thu' + [char]0x1EBF   # 'Thuế' — tránh lỗi encoding PowerShell đọc .ps1 không BOM

# sheet | ins=true: chan cot tai ColInsert; false: cot da ton tai (chi ghi header + cong thuc)
$cfg = @(
    @{ s='br22'; ins=$false; col=14; rate='M'; amt='L' },
    @{ s='br23'; ins=$true;  col=14; rate='M'; amt='L' },
    @{ s='br24'; ins=$true;  col=14; rate='M'; amt='L' },
    @{ s='mv22'; ins=$true;  col=14; rate='M'; amt='L' },
    @{ s='mv23'; ins=$true;  col=14; rate='M'; amt='L' },
    @{ s='mv24'; ins=$true;  col=14; rate='M'; amt='L' }
)

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.AskToUpdateLinks = $false
try {
    $wb = $xl.Workbooks.Open($Src, 0, $false)
    Write-Output ("Opened: " + $wb.Name + ", sheets=" + $wb.Worksheets.Count)
    $dec = [string]$xl.DecimalSeparator   # locale Vi-VN: ',' — VALUE('08.00') se loi neu khong thay
    foreach ($c in $cfg) {
        $ws = $wb.Worksheets.Item($c.s)
        $lastRow = $ws.UsedRange.Row + $ws.UsedRange.Rows.Count - 1
        $newColLetter = [string][char](64 + $c.col)   # 14 -> 'N'
        if ($c.ins) {
            $ws.Columns.Item($c.col).Insert() | Out-Null
        } else {
            $newColLetter = [string][char](64 + $c.col)
        }
        $ws.Range($newColLetter + '1').Value2 = $NewHeader
        $r = $c.rate + '2'; $a = $c.amt + '2'
        $f = '=IF(ISNUMBER(' + $r + '),' + $r + ',IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(' + $r +
             ',"KHAC: ",""),"KHAC:",""),"%",""),".", "' + $dec + '"))/100,0))*' + $a
        $ws.Range($newColLetter + '2:' + $newColLetter + $lastRow).Formula = $f
        $ws.Range($newColLetter + '2:' + $newColLetter + $lastRow).NumberFormatLocal = $ws.Range($c.amt + '2').NumberFormatLocal
        Write-Output ($c.s + ': done rows=' + ($lastRow - 1) + ' ' + $newColLetter + '2=' + $ws.Range($newColLetter + '2').Value2)
    }
    $wb.SaveAs($Dst, 51)   # 51 = xlOpenXMLWorkbook
    $wb.Close($false)
    Write-Output ("Saved: " + $Dst)
} catch {
    Write-Output ("ERROR: " + $_.Exception.Message)
} finally {
    $xl.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
}