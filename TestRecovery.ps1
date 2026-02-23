
param(
  [string]$TestDir = ".\TestRecovery",
  [int]$NumFiles = 100,          
  [int]$DeletePercent = 30   
)


function Info { param($s) Write-Host "[*] $s" -ForegroundColor Cyan }  
function Warn { param($s) Write-Host "[!] $s" -ForegroundColor Yellow }  
function Err  { param($s) Write-Host "[X] $s" -ForegroundColor Red }    

$startTime = Get-Date

if ($TestDir -match '^[A-Za-z]:\\$') {
  Err "Diretório de teste inválido (raiz detectada). Escolha um subdiretório."
  exit 1
}

Info "Diretório de teste: $TestDir"
Info "Criando pasta (se já existir, será usada)..."
New-Item -Path $TestDir -ItemType Directory -Force | Out-Null

$created = @()
Info "Gerando $NumFiles arquivos de teste..."
for ($i=1; $i -le $NumFiles; $i++) {
  $fname = "testfile_{0:D4}.txt" -f $i 
  $fpath = Join-Path $TestDir $fname 
  $content = "Arquivo teste $i - gerado em $(Get-Date -Format o)"
  Set-Content -Path $fpath -Value $content -Encoding UTF8 
  $created += $fpath  
}
Info "$($created.Count) arquivos criados."

$toDeleteCount = [math]::Ceiling($NumFiles * $DeletePercent / 100)
$toDelete = $created | Get-Random -Count $toDeleteCount
Info "Selecionados $toDeleteCount arquivos para deletar."

function Send-ToRecycleBin {
  param([string]$Path)
  try {
    $shell = New-Object -ComObject Shell.Application  
    $folder = $shell.Namespace((Get-Item $Path).DirectoryName)  
    $file = $folder.ParseName((Get-Item $Path).Name)  
    if ($null -eq $file) { return $false }
    $file.InvokeVerb("delete")  
    return $true
  } catch {
    return $false
  }
}

Info "Enviando arquivos para a Lixeira..."
$deletedMeta = @()
foreach ($f in $toDelete) {
  $ok = Send-ToRecycleBin -Path $f
  if ($ok) {
    $deletedMeta += [PSCustomObject]@{ Path=$f; Name=(Split-Path $f -Leaf) }
  } else {
    Err "Falha ao enviar para Lixeira: $f"
  }
}

Info "Processo de exclusão finalizado. Iniciando recuperação..."
Warn "NOTA: Este processo pode ser demorado dependendo do tamanho da Lixeira."

$report = @()
$recoveredCount = 0

Info "Procurando itens na Lixeira e tentando restaurar..."
$shell = New-Object -ComObject Shell.Application
$rb = $shell.Namespace(0xA) 
$rbItems = $rb.Items()

foreach ($d in $deletedMeta) {
  $restored = $false
  $usedVerb = ""

  $match = $null
  foreach ($it in $rbItems) {
    if ($it.Name -eq $d.Name) { 
      $match = $it
      break
    }
  }
  
  if ($match -ne $null) {
    try {
      try { 
        $match.InvokeVerb()  
        Start-Sleep -Milliseconds 100 
        
        if (Test-Path $d.Path) { 
          $restored = $true
          $recoveredCount++
          $usedVerb = "Padrão"
          Info "Restaurado: $($d.Name)" 
        }
      } catch {
        Warn "Erro ao restaurar $($d.Name): $_"
      }
    } catch {
      Warn "Erro ao processar item $($d.Name): $_"
    }
  } else {
    Warn "Item não encontrado na Lixeira: $($d.Name)"
  }

  $report += [PSCustomObject]@{
    NomeArquivo = $d.Name
    Restaurado = if ($restored) { "Sim" } else { "Não" }
    Metodo = $usedVerb
    DataHora = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
  }
}

Info "Processo de recuperação concluído."
Info "Total deletado: $($deletedMeta.Count)"
Info "Total recuperado: $recoveredCount"
if ($deletedMeta.Count -gt 0) {
  Info "Taxa de sucesso: $([math]::Round(($recoveredCount / $deletedMeta.Count) * 100, 2))%"
} else {
  Info "Nenhum arquivo foi deletado, então não há taxa de sucesso para calcular."
}

$timestamp = (Get-Date).ToString("yyyyMMdd_HHmmss")
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
$reportPath = Join-Path $scriptDir ("recovery_report_$timestamp.csv")
try {
  $report | Export-Csv -Path $reportPath -NoTypeInformation -Encoding UTF8
  Info "Relatório salvo: $reportPath"
} catch {
  Warn "Falha ao salvar relatório CSV: $_"
}

$endTime = Get-Date
$timeTaken = $endTime - $startTime
Info "Tempo total de execução: $($timeTaken.ToString('hh\:mm\:ss'))"


Info "Fim do teste. Verifique o relatório para detalhes."
