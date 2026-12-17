$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$ExcelPath = "C:\Users\thiago.bdsilva\OneDrive - AEGEA Saneamento e Participações S.A\Desktop\ARQUIVO I.A\ESTOQUE UNIFICADO AMBIENTAL CE.xlsx"
$SheetName = "ESTOQUE UNIFICADO AMBIENTAL CE"
$DataFile = Join-Path $Root "dados.json"
$Port = 8765

function Get-CellValue($Array, [int]$Row, [int]$Col) {
    return $Array.GetValue($Row, $Col)
}
function To-Number($Value) {
    if ($null -eq $Value -or "$Value" -eq "") { return 0.0 }
    try { return [double]$Value } catch { return 0.0 }
}
function Export-ExcelData {
    if (!(Test-Path -LiteralPath $ExcelPath)) {
        @{ok=$false;error="Excel não encontrado neste caminho: $ExcelPath";updated=(Get-Date).ToString("dd/MM/yyyy HH:mm:ss");items=@();headers=@()} |
          ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $DataFile -Encoding UTF8
        return
    }
    $excel=$null
    $book=$null
    try {
        $excel=New-Object -ComObject Excel.Application
        $excel.Visible=$false
        $excel.DisplayAlerts=$false
        $book=$excel.Workbooks.Open($ExcelPath,0,$true)
        $sheet=$book.Worksheets.Item($SheetName)
        $used=$sheet.UsedRange
        $values=$used.Value2
        $rowCount=$used.Rows.Count
        $colCount=$used.Columns.Count
        $headers=@()
        for($c=1;$c -le $colCount;$c++){
            $h=Get-CellValue $values 2 $c
            if($null -eq $h){$h=""}
            $headers+= [string]$h
        }
        $items=@()
        for($r=3;$r -le $rowCount;$r++){
            $code=Get-CellValue $values $r 1
            $desc=Get-CellValue $values $r 2
            if($null -eq $code -and [string]::IsNullOrWhiteSpace([string]$desc)){continue}
            $sectors=@()
            $totalQty=0.0
            $totalValue=0.0
            for($c=5;$c -le $colCount;$c+=2){
                $sectorName=[string](Get-CellValue $values 2 $c)
                $qty=To-Number (Get-CellValue $values $r $c)
                $value=0.0
                if(($c+1) -le $colCount){$value=To-Number (Get-CellValue $values $r ($c+1))}
                $totalQty+=$qty
                $totalValue+=$value
                if($qty -ne 0 -or $value -ne 0){$sectors+=@{nome=$sectorName;quantidade=$qty;valor=$value}}
            }
            $items+=@{codigo=[string]$code;descricao=[string]$desc;unidade=[string](Get-CellValue $values $r 3);tipo=[string](Get-CellValue $values $r 4);setores=$sectors;saldoTotal=$totalQty;valorTotal=$totalValue}
        }
        @{ok=$true;updated=(Get-Date).ToString("dd/MM/yyyy HH:mm:ss");headers=$headers;items=$items;source=$ExcelPath} |
          ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $DataFile -Encoding UTF8
        Write-Host "Excel carregado: $($items.Count) materiais."
    } catch {
        @{ok=$false;error=$_.Exception.Message;updated=(Get-Date).ToString("dd/MM/yyyy HH:mm:ss");items=@();headers=@()} |
          ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $DataFile -Encoding UTF8
        Write-Host "ERRO AO LER EXCEL: $($_.Exception.Message)" -ForegroundColor Red
    } finally {
        if($book){$book.Close($false)|Out-Null}
        if($excel){$excel.Quit()|Out-Null;[void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)}
    }
}
Export-ExcelData
$lastWrite=[datetime]::MinValue
$lastLength=-1L
if(Test-Path -LiteralPath $ExcelPath){
    $fi=Get-Item -LiteralPath $ExcelPath
    $lastWrite=$fi.LastWriteTimeUtc
    $lastLength=$fi.Length
}
$listener=New-Object System.Net.HttpListener
$listener.Prefixes.Add("http://localhost:$Port/")
try{$listener.Start()}catch{Write-Host "Porta $Port indisponível. Feche outro painel e tente novamente." -ForegroundColor Red;Read-Host;exit}
Write-Host "SERVIDOR INICIADO: http://localhost:$Port/" -ForegroundColor Green
Write-Host "Mantenha esta janela aberta. Ctrl+C encerra o painel."
Start-Process "http://localhost:$Port/"
$pending=$listener.BeginGetContext($null,$null)
try{
    while($listener.IsListening){
        if(Test-Path -LiteralPath $ExcelPath){
            $fi=Get-Item -LiteralPath $ExcelPath
            $stamp=$fi.LastWriteTimeUtc
            $length=$fi.Length
            if($stamp -ne $lastWrite -or $length -ne $lastLength){
                Start-Sleep -Milliseconds 1400
                # Confirm file has finished writing/syncing before reading.
                $fi2=Get-Item -LiteralPath $ExcelPath
                if($fi2.Length -eq $length){
                    Export-ExcelData
                    $lastWrite=$fi2.LastWriteTimeUtc
                    $lastLength=$fi2.Length
                    Write-Host "Excel detectado e relido: $(Get-Date -Format HH:mm:ss)" -ForegroundColor Cyan
                }
            }
        }
        if($pending.AsyncWaitHandle.WaitOne(250)){
            $ctx=$listener.EndGetContext($pending)
            $pending=$listener.BeginGetContext($null,$null)
            try{
                $urlPath=$ctx.Request.Url.AbsolutePath
                if($urlPath -eq "/refresh"){
                    Export-ExcelData
                    $lastWrite=(Get-Item -LiteralPath $ExcelPath).LastWriteTimeUtc
                    $lastLength=(Get-Item -LiteralPath $ExcelPath).Length
                    $bytes=[System.Text.Encoding]::UTF8.GetBytes('{"refreshed":true}')
                    $ctx.Response.ContentType="application/json; charset=utf-8"
                }elseif($urlPath -eq "/dados.json"){
                    if(!(Test-Path $DataFile)){Export-ExcelData}
                    $bytes=[System.IO.File]::ReadAllBytes($DataFile)
                    $ctx.Response.ContentType="application/json; charset=utf-8"
                }elseif($urlPath -eq "/" -or $urlPath -eq "/index.html"){
                    $bytes=[System.IO.File]::ReadAllBytes((Join-Path $Root "Dashboard.html"))
                    $ctx.Response.ContentType="text/html; charset=utf-8"
                }else{
                    $ctx.Response.StatusCode=404
                    $bytes=[System.Text.Encoding]::UTF8.GetBytes("Not found")
                }
                $ctx.Response.Headers.Add("Cache-Control","no-store")
                $ctx.Response.ContentLength64=$bytes.Length
                $ctx.Response.OutputStream.Write($bytes,0,$bytes.Length)
            }catch{}finally{$ctx.Response.Close()}
        }
    }
}catch{
    Write-Host "Servidor interrompido: $($_.Exception.Message)" -ForegroundColor Yellow
}finally{
    $listener.Stop()
    $listener.Close()
}
