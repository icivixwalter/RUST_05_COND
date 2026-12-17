# =====================================================================
#  03_CARICA_ACQUA.ps1
#  Carica la tabella a consumo T_IDR (servizio idrico) di LE TORRI
#  da SRC\DATI\LETORRI_ACQUA_2023.csv, trascritto dagli elaborati
#  "SERVIZIO IDRICO INTEGRATO consumi 2023" e "SCHEMA LETTURA ACQUA
#  Torre A / Torre B" (assemblea 18/04/2024, firmati dall'amministratore).
#
#  Peso di ogni unità = importo addebitato all'utenza MENO gli interessi
#  di mora (addebito personale): quota fissa 167,48 + m³ x 1,3854.
#  Millesimi T_IDR = peso / totale x 1000.
#  Sostituisce solo le righe di T_IDR; gli altri dati non sono toccati.
#  Uso: powershell -File 03_CARICA_ACQUA.ps1 [-Csv percorso]
# =====================================================================
param([string]$Csv = (Join-Path $PSScriptRoot 'DATI\LETORRI_ACQUA_2023.csv'))
$ErrorActionPreference = 'Stop'
$inv = [Globalization.CultureInfo]::InvariantCulture
$BE  = Join-Path (Split-Path $PSScriptRoot -Parent) 'MDB\05_MAST_DATI.accdb'
$LOG = Join-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) 'LOG\MAST\acqua.log'   # fuori da git, si aggiunge (regola d'oro 7)
New-Item -ItemType Directory -Force (Split-Path $LOG) | Out-Null
function L($s) { $r = (Get-Date -Format 'HH:mm:ss') + ' ' + $s; Write-Output $r; Add-Content -Path $LOG -Value $r -Encoding UTF8 }
Add-Content -Path $LOG -Value ('===== {0:yyyy-MM-dd HH:mm:ss} 03_CARICA_ACQUA' -f (Get-Date)) -Encoding UTF8

# utenze dell'elaborato che nel MASTER sono un'unica unità accorpata
$alias = @{ 'B202'='B202/3'; 'B203'='B202/3'; 'B310'='B310/1'; 'B311'='B310/1'; 'B314'='B314/15'; 'B315'='B314/15' }

$righe = Import-Csv -Path $Csv -Delimiter ';'
$dbe = New-Object -ComObject DAO.DBEngine.120
$db  = $dbe.OpenDatabase($BE)
try {
  $rs = $db.OpenRecordset("SELECT t.ID_TAB FROM P05_MAST_TB06_TABELLE_MILL t INNER JOIN P05_MAST_TB01_CONDOMINI c ON t.ID_COND=c.ID_COND WHERE c.COD_COND='LETORRI' AND t.COD_TAB='T_IDR'")
  if ($rs.EOF) { throw 'Tabella T_IDR di LETORRI non trovata' }
  $idTab = [int]$rs.Fields.Item(0).Value; $rs.Close()

  # unità LETORRI per interno
  $unita = @{}
  $rs = $db.OpenRecordset("SELECT u.ID_UNITA, u.INTERNO FROM P05_MAST_TB04_UNITA u INNER JOIN P05_MAST_TB01_CONDOMINI c ON u.ID_COND=c.ID_COND WHERE c.COD_COND='LETORRI' AND u.INTERNO Is Not Null")
  while (-not $rs.EOF) {
    $k = ([string]$rs.Fields.Item(1).Value).Trim().ToUpper()
    if ($k -and -not $unita.ContainsKey($k)) { $unita[$k] = [int]$rs.Fields.Item(0).Value }
    $rs.MoveNext()
  }
  $rs.Close()

  $peso = @{}; $tot = 0.0; $mc = 0; $nonTrovate = @()
  foreach ($r in $righe) {
    $int = $r.INTERNO.Trim().ToUpper()
    if ($alias.ContainsKey($int)) { $int = $alias[$int] }
    $w = [double]::Parse($r.IMPORTO_TOTALE, $inv) - [double]::Parse($r.MORA, $inv)
    $mc += [int]$r.MC
    if (-not $unita.ContainsKey($int)) { $nonTrovate += $r.INTERNO; continue }
    $id = $unita[$int]
    if ($peso.ContainsKey($id)) { $peso[$id] += $w } else { $peso[$id] = $w }
    $tot += $w
  }
  if ($nonTrovate.Count -gt 0) { throw ("Interni non trovati nel MASTER: " + ($nonTrovate -join ', ')) }
  L ("Utenze lette: {0}  m3: {1}  importo ripartibile (senza mora): {2:N2}  unita: {3}" -f $righe.Count, $mc, $tot, $peso.Count)

  $db.Execute("DELETE FROM P05_MAST_TB07_MILLESIMI WHERE ID_TAB=$idTab", 128)
  $somma = 0.0
  foreach ($id in $peso.Keys) {
    $m = [math]::Round($peso[$id] / $tot * 1000, 4)
    $somma += $m
    $db.Execute(("INSERT INTO P05_MAST_TB07_MILLESIMI (ID_TAB, ID_UNITA, MILLESIMI) VALUES ({0}, {1}, {2})" -f $idTab, $id, $m.ToString('R', $inv)), 128)
  }
  $nota = "Millesimi a consumo da elaborato servizio idrico consumi 2023 (letture 07/03/2023-06/03/2024, $mc m3). Peso = quota fissa + consumo, esclusa mora. Caricata con 03_CARICA_ACQUA.ps1"
  $db.Execute(("UPDATE P05_MAST_TB06_TABELLE_MILL SET TOT_TEORICO=1000, ANNOTAZIONI='{0}' WHERE ID_TAB={1}" -f $nota.Replace("'", "''"), $idTab), 128)
  L ("T_IDR caricata: {0} unita, totale millesimi {1}" -f $peso.Count, [math]::Round($somma, 4))
}
finally { $db.Close() }
