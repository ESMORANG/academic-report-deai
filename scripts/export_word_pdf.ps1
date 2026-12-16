param(
    [Parameter(Mandatory = $true)]
    [string]$DocxPath,
    [string]$PdfPath = ""
)

$ErrorActionPreference = "Stop"
$docx = (Resolve-Path $DocxPath).Path
if (-not $PdfPath) {
    $PdfPath = [System.IO.Path]::ChangeExtension($docx, ".pdf")
}

# 仅清理没有主窗口的残留 COM 后台 WINWORD 进程，不触碰用户打开的有窗口 Word
Get-Process WINWORD -ErrorAction SilentlyContinue |
    Where-Object { $_.MainWindowHandle -eq 0 } |
    Stop-Process -Force -ErrorAction SilentlyContinue

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    # 使用单参数 Open() 和无参数 Close()/Quit()，规避 PowerShell COM [ref] 参数报错与挂起
    $doc = $word.Documents.Open($docx)
    foreach ($toc in $doc.TablesOfContents) {
        $toc.Update()
    }
    $doc.Fields.Update() | Out-Null
    $doc.Save()
    $doc.ExportAsFixedFormat($PdfPath, 17)
    Write-Output "PAGES=$($doc.ComputeStatistics(2))"
    $doc.Close()
} finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}
Write-Output "EXPORT_OK | PDF=$PdfPath"
