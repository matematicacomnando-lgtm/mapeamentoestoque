param([int]$Port = 8765)
$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$HtmlPath = Join-Path $Root "index.html"
$ExcelPath = "C:\Users\fernando.jesus\Desktop\Mapeamento Almoxarifado APP\Mapeamento1.xlsx"
$SheetName = "Mapeamento"

function Read-ZipXml($Zip, [string]$EntryName) {
    $entry = $Zip.GetEntry($EntryName)
    if ($null -eq $entry) { throw "Não encontrei '$EntryName' dentro do arquivo Excel." }
    $stream = $entry.Open()
    try {
        $reader = New-Object System.IO.StreamReader($stream)
        try { [xml]$doc = $reader.ReadToEnd(); return $doc }
        finally { $reader.Dispose() }
    } finally { $stream.Dispose() }
}
function Get-CellText($Cell, $SharedStrings) {
    $type = $Cell.GetAttribute("t")
    if ($type -eq "inlineStr") {
        $nodes = $Cell.SelectNodes(".//*[local-name()='t']")
        $parts = @(); foreach ($n in $nodes) { $parts += $n.InnerText }
        return ($parts -join "")
    }
    $v = $Cell.SelectSingleNode("./*[local-name()='v']")
    if ($null -eq $v) { return "" }
    $value = [string]$v.InnerText
    if ($type -eq "s") {
        $index = 0
        if ([int]::TryParse($value,[ref]$index) -and $index -ge 0 -and $index -lt $SharedStrings.Count) { return [string]$SharedStrings[$index] }
        return ""
    }
    return $value
}
function Get-XlsxData {
    if (!(Test-Path -LiteralPath $ExcelPath -PathType Leaf)) {
        throw "Planilha não encontrada em: $ExcelPath`nConfira o nome do arquivo e o caminho no Servidor.ps1."
    }
    $file = [System.IO.File]::Open($ExcelPath,[System.IO.FileMode]::Open,[System.IO.FileAccess]::Read,[System.IO.FileShare]::ReadWrite)
    $zip = New-Object System.IO.Compression.ZipArchive($file,[System.IO.Compression.ZipArchiveMode]::Read,$false)
    try {
        $shared = @()
        if ($zip.GetEntry("xl/sharedStrings.xml")) {
            $sx = Read-ZipXml $zip "xl/sharedStrings.xml"
            foreach ($si in $sx.SelectNodes("//*[local-name()='si']")) {
                $parts=@(); foreach($t in $si.SelectNodes(".//*[local-name()='t']")) { $parts += $t.InnerText }
                $shared += ,($parts -join "")
            }
        }
        $book = Read-ZipXml $zip "xl/workbook.xml"
        $rels = Read-ZipXml $zip "xl/_rels/workbook.xml.rels"
        $sheet = $book.SelectNodes("//*[local-name()='sheet']") | Where-Object { $_.GetAttribute("name") -eq $SheetName } | Select-Object -First 1
        if ($null -eq $sheet) { throw "A aba '$SheetName' não existe no Excel. Confira o nome da guia." }
        $rid = $sheet.GetAttribute("id","http://schemas.openxmlformats.org/officeDocument/2006/relationships")
        $rel = $rels.SelectNodes("//*[local-name()='Relationship']") | Where-Object { $_.GetAttribute("Id") -eq $rid } | Select-Object -First 1
        if ($null -eq $rel) { throw "Não foi possível localizar o arquivo XML da aba '$SheetName'." }
        $target = $rel.GetAttribute("Target")
        if ($target.StartsWith("/")) { $entryName = $target.TrimStart("/") }
        elseif ($target.StartsWith("xl/")) { $entryName = $target }
        else { $entryName = "xl/" + $target }
        $sheetXml = Read-ZipXml $zip $entryName
        $matrix = New-Object System.Collections.Generic.List[object]
        foreach ($row in $sheetXml.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']")) {
            $values = @{}
            foreach ($cell in $row.SelectNodes("./*[local-name()='c']")) {
                $ref = $cell.GetAttribute("r")
                if ($ref -match "^([A-Z]+)") {
                    $letters = $Matches[1]; $col=0
                    foreach($ch in $letters.ToCharArray()) { $col=$col*26+([int][char]$ch-[int][char]'A'+1) }
                    $values[$col] = Get-CellText $cell $shared
                }
            }
            $matrix.Add($values)
        }
        if ($matrix.Count -lt 2) { return @() }
        $headers=@()
        for($i=1;$i -le 7;$i++) { $headers += [string]$matrix[0][$i] }
        $expected=@("Localização","Prédio","Andar","Código","Descrição do Material","Unidade medida","Tipo De Material")
        $out=New-Object System.Collections.Generic.List[object]
        for($r=1;$r -lt $matrix.Count;$r++) {
            $item=[ordered]@{}
            for($c=1;$c -le 7;$c++) {
                $key=$headers[$c-1]
                if ([string]::IsNullOrWhiteSpace($key)) { $key=$expected[$c-1] }
                $item[$key]=[string]$matrix[$r][$c]
            }
            if (-not [string]::IsNullOrWhiteSpace([string]$item["Código"]) -or -not [string]::IsNullOrWhiteSpace([string]$item["Descrição do Material"])) {
                $out.Add([pscustomobject]$item)
            }
        }
        return $out.ToArray()
    } finally { $zip.Dispose(); $file.Dispose() }
}
Add-Type -AssemblyName System.IO.Compression
if (!(Test-Path $HtmlPath)) { throw "index.html não encontrado na pasta do projeto." }
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add("http://localhost:$Port/")
try {
    $listener.Start()
    Write-Host ""
    Write-Host "DASHBOARD DO ALMOXARIFADO" -ForegroundColor Cyan
    Write-Host "Endereço: http://localhost:$Port/" -ForegroundColor Green
    Write-Host "Planilha: $ExcelPath"
    Write-Host "Aba: $SheetName"
    Write-Host "Mantenha esta janela aberta. Para encerrar, pressione Ctrl+C."
    try {
        $test = Get-XlsxData
        Write-Host ("Planilha lida com sucesso: {0} registros." -f $test.Count) -ForegroundColor Green
    } catch { Write-Host ("ATENÇÃO: " + $_.Exception.Message) -ForegroundColor Yellow }
    Start-Process "http://localhost:$Port/"
    while ($listener.IsListening) {
        $ctx=$listener.GetContext()
        try {
            $path=$ctx.Request.Url.AbsolutePath
            $ctx.Response.Headers["Cache-Control"]="no-store"
            if ($path -eq "/data") {
                try {
                    $rows=@(Get-XlsxData)
                    $info=Get-Item -LiteralPath $ExcelPath
                    $signature=$info.LastWriteTimeUtc.Ticks.ToString()+"-"+$info.Length
                    $payload=@{signature=$signature;rows=$rows;count=$rows.Count;error=$null} | ConvertTo-Json -Depth 8 -Compress
                    $bytes=[Text.Encoding]::UTF8.GetBytes($payload)
                    $ctx.Response.ContentType="application/json; charset=utf-8"
                } catch {
                    $payload=@{signature="error";rows=@();error=$_.Exception.Message} | ConvertTo-Json -Depth 5 -Compress
                    $bytes=[Text.Encoding]::UTF8.GetBytes($payload)
                    $ctx.Response.StatusCode=500
                    $ctx.Response.ContentType="application/json; charset=utf-8"
                    Write-Host ("Erro ao ler Excel: " + $_.Exception.Message) -ForegroundColor Red
                }
            } elseif ($path -eq "/" -or $path -eq "/index.html") {
                $bytes=[IO.File]::ReadAllBytes($HtmlPath)
                $ctx.Response.ContentType="text/html; charset=utf-8"
            } else {
                $ctx.Response.StatusCode=404
                $bytes=[Text.Encoding]::UTF8.GetBytes("Not found")
            }
            $ctx.Response.ContentLength64=$bytes.Length
            $ctx.Response.OutputStream.Write($bytes,0,$bytes.Length)
        } catch { Write-Host $_.Exception.Message -ForegroundColor Red }
        finally { $ctx.Response.Close() }
    }
} finally { if ($listener.IsListening) {$listener.Stop()}; $listener.Close() }
