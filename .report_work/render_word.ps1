param([string]$InputPath = 'C:\Users\lanan\Desktop\毕设\自闭症AI智能玩偶初步调研与方案构思.docx')
$ErrorActionPreference = 'Stop'
$taskRoot = 'C:\Users\lanan\Desktop\毕设\.report_work'
$taskDocx = $InputPath
$taskPdf = Join-Path $taskRoot 'preview.pdf'
$wordApp = $null
$taskDocument = $null
try {
    $wordApp = New-Object -ComObject Word.Application
    $wordApp.Visible = $false
    $wordApp.DisplayAlerts = 0
    $taskDocument = $wordApp.Documents.Open($taskDocx, $false, $true, $false)
    $taskDocument.Repaginate()
    $pageCount = $taskDocument.ComputeStatistics(2)
    $taskDocument.ExportAsFixedFormat($taskPdf,17)
    $pageRecords = @()
    for ($pageNumber = 1; $pageNumber -le $pageCount; $pageNumber++) {
        $startRange = $taskDocument.GoTo(1,1,$pageNumber)
        if ($pageNumber -lt $pageCount) {
            $endRange = $taskDocument.GoTo(1,1,($pageNumber+1))
            $endPosition = $endRange.Start
        } else { $endPosition = $taskDocument.Content.End }
        $pageText = $taskDocument.Range($startRange.Start,$endPosition).Text
        $pageRecords += [pscustomobject]@{page=$pageNumber;characters=$pageText.Length;text=$pageText}
    }
    $pageRecords | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $taskRoot 'page_text.json') -Encoding utf8
    [pscustomobject]@{pages=$pageCount;pdf=$taskPdf} | ConvertTo-Json
} finally {
    if ($null -ne $taskDocument) { $taskDocument.Close(0); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($taskDocument) }
    if ($null -ne $wordApp) { $wordApp.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wordApp) }
}
