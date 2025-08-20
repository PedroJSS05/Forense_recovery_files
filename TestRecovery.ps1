<#
Cabeçalho de documentação do script
Descreve o propósito, uso e avisos
#>
param(
  [string]$TestDir = ".\TestRecovery",
  [int]$NumFiles = 100,                                         # Parâmetro: número de arquivos a criar
  [int]$DeletePercent = 30                                      # Parâmetro: porcentagem de arquivos a deletar
)

# Funções para output colorido no console
function Info { param($s) Write-Host "[*] $s" -ForegroundColor Cyan }    # Informações
function Warn { param($s) Write-Host "[!] $s" -ForegroundColor Yellow }  # Avisos
function Err  { param($s) Write-Host "[X] $s" -ForegroundColor Red }     # Erros

# Medir tempo inicial de execução
$startTime = Get-Date

# Segurança básica - impede execução em diretórios raiz
if ($TestDir -match '^[A-Za-z]:\\$') {
  Err "Diretório de teste inválido (raiz detectada). Escolha um subdiretório."
  exit 1
}

# Criação do diretório de teste
Info "Diretório de teste: $TestDir"
Info "Criando pasta (se já existir, será usada)..."
New-Item -Path $TestDir -ItemType Directory -Force | Out-Null

# Criação dos arquivos de teste
$created = @()
Info "Gerando $NumFiles arquivos de teste..."
for ($i=1; $i -le $NumFiles; $i++) {
  $fname = "testfile_{0:D4}.txt" -f $i  # Nome do arquivo com formatação
  $fpath = Join-Path $TestDir $fname     # Caminho completo do arquivo
  $content = "Arquivo teste $i - gerado em $(Get-Date -Format o)"  # Conteúdo do arquivo
  Set-Content -Path $fpath -Value $content -Encoding UTF8  # Escreve o arquivo
  $created += $fpath  # Adiciona à lista de arquivos criados
}
Info "$($created.Count) arquivos criados."

# Seleção aleatória de arquivos para deletar
$toDeleteCount = [math]::Ceiling($NumFiles * $DeletePercent / 100)
$toDelete = $created | Get-Random -Count $toDeleteCount
Info "Selecionados $toDeleteCount arquivos para deletar."

# Função para enviar arquivos para a Lixeira
function Send-ToRecycleBin {
  param([string]$Path)
  try {
    $shell = New-Object -ComObject Shell.Application  # Objeto Shell do Windows
    $folder = $shell.Namespace((Get-Item $Path).DirectoryName)  # Pasta do arquivo
    $file = $folder.ParseName((Get-Item $Path).Name)  # Arquivo
    if ($null -eq $file) { return $false }
    $file.InvokeVerb("delete")  # Executa ação "delete" (envia para Lixeira)
    return $true
  } catch {
    return $false
  }
}

# Processo de deleção dos arquivos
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

# Início do processo de recuperação
Info "Processo de exclusão finalizado. Iniciando recuperação..."
Warn "NOTA: Este processo pode ser demorado dependendo do tamanho da Lixeira."

# Preparação do relatório
$report = @()
$recoveredCount = 0

# Processo de recuperação dos arquivos da Lixeira
Info "Procurando itens na Lixeira e tentando restaurar..."
$shell = New-Object -ComObject Shell.Application
$rb = $shell.Namespace(0xA)  # Namespace da Lixeira (0xA = Recycle Bin)
$rbItems = $rb.Items()  # Itens na Lixeira

# Loop através de cada arquivo deletado
foreach ($d in $deletedMeta) {
  $restored = $false
  $usedVerb = ""

  # Procura o item na Lixeira
  $match = $null
  foreach ($it in $rbItems) {
    if ($it.Name -eq $d.Name) { 
      $match = $it
      break
    }
  }
  
  # Tenta restaurar se encontrado na Lixeira
  if ($match -ne $null) {
    try {
      try { 
        $match.InvokeVerb()  # Tenta restaurar com verbo padrão
        Start-Sleep -Milliseconds 100  # Pequena pausa para o sistema processar
        
        if (Test-Path $d.Path) {  # Verifica se o arquivo foi restaurado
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

  # Adiciona registro ao relatório
  $report += [PSCustomObject]@{
    NomeArquivo = $d.Name
    Restaurado = if ($restored) { "Sim" } else { "Não" }
    Metodo = $usedVerb
    DataHora = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
  }
}

# Estatísticas finais
Info "Processo de recuperação concluído."
Info "Total deletado: $($deletedMeta.Count)"
Info "Total recuperado: $recoveredCount"
if ($deletedMeta.Count -gt 0) {
  Info "Taxa de sucesso: $([math]::Round(($recoveredCount / $deletedMeta.Count) * 100, 2))%"
} else {
  Info "Nenhum arquivo foi deletado, então não há taxa de sucesso para calcular."
}

# Exportar relatório CSV - MODIFICADO para salvar na pasta do script
$timestamp = (Get-Date).ToString("yyyyMMdd_HHmmss")
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition  # Pasta do script
$reportPath = Join-Path $scriptDir ("recovery_report_$timestamp.csv")  # Caminho completo do relatório
try {
  $report | Export-Csv -Path $reportPath -NoTypeInformation -Encoding UTF8
  Info "Relatório salvo: $reportPath"
} catch {
  Warn "Falha ao salvar relatório CSV: $_"
}

# Cálculo e exibição do tempo de execução - NOVO
$endTime = Get-Date
$timeTaken = $endTime - $startTime
Info "Tempo total de execução: $($timeTaken.ToString('hh\:mm\:ss'))"

Info "Fim do teste. Verifique o relatório para detalhes."