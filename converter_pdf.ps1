# Converte o inteiro teor (.doc do TJRS, ou .txt quando não há .doc) em PDF usando o Microsoft Word.
# Lê a lista de arquivos gerada por analisar_tjrs.py (mapa_pdfs.csv: origem;destino).
# Uso: powershell -ExecutionPolicy Bypass -File converter_pdf.ps1 <caminho do mapa_pdfs.csv>
param([Parameter(Mandatory = $true)][string]$Mapa)

$itens = Import-Csv -Path $Mapa -Delimiter ';' -Encoding UTF8
$pendentes = @($itens | Where-Object { -not (Test-Path -LiteralPath $_.destino) })
Write-Output "PDFs a gerar: $($pendentes.Count) de $($itens.Count)"
if ($pendentes.Count -eq 0) { exit 0 }

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$n = 0
try {
    foreach ($it in $pendentes) {
        $n++
        try {
            # ConfirmConversions=false, ReadOnly=true, AddToRecentFiles=false
            $doc = $word.Documents.Open($it.origem, $false, $true, $false)
            $doc.SaveAs2($it.destino, 17)   # 17 = PDF
            $doc.Close(0)
        } catch {
            Write-Output "ERRO ao converter $($it.origem): $($_.Exception.Message)"
        }
        if ($n % 25 -eq 0) { Write-Output "   $n/$($pendentes.Count) PDFs" }
    }
} finally {
    $word.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
Write-Output "Conversão concluída."
