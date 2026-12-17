# =====================================================================
#  02_CREA_FRONTEND.ps1
#  Crea 05_MAST_GESTIONE.accdb (front-end): collega 05_MAST_DATI.accdb, importa i
#  moduli VBA e genera query, maschere e report (CostruisciTutto).
#  Uso:  powershell -File 02_CREA_FRONTEND.ps1 [-Root <cartella del macro 05_COND>]
# =====================================================================
param([string]$Root = (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent), [switch]$Test)
$ErrorActionPreference = 'Stop'
$MASTER = Join-Path $Root '05_MAST\MDB'
$SRC    = $PSScriptRoot
$FE     = Join-Path $MASTER '05_MAST_GESTIONE.accdb'
$BE     = Join-Path $MASTER '05_MAST_DATI.accdb'
$LOGDIR = Join-Path $Root 'LOG\MAST'   # log fuori da git, si aggiungono (regola d'oro 7)
New-Item -ItemType Directory -Force $LOGDIR | Out-Null
$LOG    = Join-Path $LOGDIR 'frontend.log'
if (-not (Test-Path $BE)) { throw "Back-end mancante: eseguire prima 01_CREA_BACKEND.ps1" }
Add-Content -Path $LOG -Value ('===== {0:yyyy-MM-dd HH:mm:ss} 02_CREA_FRONTEND' -f (Get-Date)) -Encoding UTF8
if (Test-Path $FE) {
  $bak = $FE -replace '\.accdb$', ('_BAK_{0:yyyyMMdd_HHmmss}.accdb' -f (Get-Date))
  Move-Item $FE $bak
  Write-Output "Front-end esistente salvato in $bak"
}

# moduli in ANSI (Windows-1252) per LoadFromText
$tmp = Join-Path $env:TEMP 'MASTER_BUILD'; New-Item -ItemType Directory -Force $tmp | Out-Null
$enc = [Text.Encoding]::GetEncoding(1252)
foreach ($m in 'P05_MAST_TB00_Mdl_01_CORE', 'P05_MAST_TB00_Mdl_02_COSTRUZIONE') {
  $txt = [IO.File]::ReadAllText((Join-Path $SRC "$m.bas"), [Text.Encoding]::UTF8)
  $txt = $txt -replace "`r?`n", "`r`n"
  [IO.File]::WriteAllText((Join-Path $tmp "$m.txt"), $txt, $enc)
}

$prima = @(Get-Process MSACCESS -ErrorAction SilentlyContinue | ForEach-Object Id)
$acc = New-Object -ComObject Access.Application
$pid_ = @(Get-Process MSACCESS | Where-Object { $prima -notcontains $_.Id } | ForEach-Object Id)
Set-Content -Path (Join-Path $LOGDIR 'access.pid') -Value ($pid_ -join ',')
try {
  $acc.Visible = $true
  $acc.AutomationSecurity = 1   # senza: il Centro protezione blocca il codice VBA della sessione automatica
  $acc.NewCurrentDatabase($FE)
  $acc.LoadFromText(5, 'P05_MAST_TB00_Mdl_01_CORE', (Join-Path $tmp 'P05_MAST_TB00_Mdl_01_CORE.txt'))
  $acc.LoadFromText(5, 'P05_MAST_TB00_Mdl_02_COSTRUZIONE', (Join-Path $tmp 'P05_MAST_TB00_Mdl_02_COSTRUZIONE.txt'))
  Write-Output 'Moduli importati, costruzione in corso...'
  $res = $acc.Run('CostruisciTutto')
  Write-Output "Esito: $res"
  if (Test-Path $LOG) { Get-Content $LOG | Select-Object -Last 15 }
  if ($Test -and $res -eq 'OK') {
    # collaudo nella stessa sessione, poi rimozione del modulo di prova
    $t = [IO.File]::ReadAllText((Join-Path $SRC 'P05_MAST_TB00_Mdl_03_COLLAUDO.bas'), [Text.Encoding]::UTF8) -replace "`r?`n", "`r`n"
    [IO.File]::WriteAllText((Join-Path $tmp 'P05_MAST_TB00_Mdl_03_COLLAUDO.txt'), $t, $enc)
    $acc.LoadFromText(5, 'P05_MAST_TB00_Mdl_03_COLLAUDO', (Join-Path $tmp 'P05_MAST_TB00_Mdl_03_COLLAUDO.txt'))
    Write-Output ("Collaudo: " + $acc.Run('TestTutto'))
    $acc.DoCmd.DeleteObject(5, 'P05_MAST_TB00_Mdl_03_COLLAUDO')
  }
}
finally {
  try { $acc.CloseCurrentDatabase() } catch {}
  try { $acc.Quit() } catch {}
  [Runtime.InteropServices.Marshal]::ReleaseComObject($acc) | Out-Null
}
