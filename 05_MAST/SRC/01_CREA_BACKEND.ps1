# =====================================================================
#  01_CREA_BACKEND.ps1
#  Crea 05_MAST_DATI.accdb (back-end) con lo schema normalizzato
#  multicondominio / multianno e migra i dati dai vecchi database.
#  Uso:  powershell -File 01_CREA_BACKEND.ps1 [-Root <cartella del macro 05_COND>]
# =====================================================================
param([string]$Root = (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent))
$ErrorActionPreference = 'Stop'

$MASTER = Join-Path $Root '05_MAST\MDB'
$BE     = Join-Path $MASTER '05_MAST_DATI.accdb'
$ANAGR  = Join-Path $Root '05_ANAG\MDB\05_ANAG_DATI.mdb'
$GIUR   = Join-Path $Root '05_GIUR\MDB\05_GIUR_DATI.mdb'
$PREV   = Join-Path $Root '05_PREV\MDB\05_PREV_PREVENTIVO.mdb'
$CONS   = Join-Path $Root '05_CONS\MDB\05_CONS_CONSUNTIVO.mdb'
$LOG    = Join-Path $Root 'LOG\MAST\migrazione.log'   # log fuori da git, si aggiunge (regola d'oro 7)
New-Item -ItemType Directory -Force (Split-Path $LOG) | Out-Null

function Log($m) { $l = "{0:HH:mm:ss} {1}" -f (Get-Date), $m; Write-Output $l; Add-Content -Path $LOG -Value $l -Encoding UTF8 }
Add-Content -Path $LOG -Value ('===== {0:yyyy-MM-dd HH:mm:ss} 01_CREA_BACKEND' -f (Get-Date)) -Encoding UTF8

if (Test-Path $BE) {
  $bak = $BE -replace '\.accdb$', ('_BAK_{0:yyyyMMdd_HHmmss}.accdb' -f (Get-Date))
  Move-Item $BE $bak
  Log "Back-end esistente salvato in $bak"
}

$dbe = New-Object -ComObject DAO.DBEngine.120
# dbLangGeneral ; dbVersion120 = 128
$db = $dbe.CreateDatabase($BE, ';LANGID=0x0410;CP=1252;COUNTRY=0', 128)
function X([string]$sql) {
  try { $db.Execute($sql, 128) }  # dbFailOnError
  catch { Log "ERRORE SQL: $sql"; throw }
}
function N([string]$sql) { $rs = $db.OpenRecordset($sql); $v = $rs.Fields(0).Value; $rs.Close(); return $v }

# ---------------------------------------------------------------------
#  SCHEMA
# ---------------------------------------------------------------------
X @"
CREATE TABLE P05_MAST_TB01_CONDOMINI (
  ID_COND COUNTER CONSTRAINT PK_COND PRIMARY KEY,
  COD_COND TEXT(20) NOT NULL CONSTRAINT UQ_COND UNIQUE,
  DENOMINAZIONE TEXT(120), INDIRIZZO TEXT(120), CITTA TEXT(60), CAP TEXT(10),
  COD_FISCALE TEXT(20), BANCA TEXT(80), IBAN TEXT(40), AMMINISTRATORE TEXT(80),
  ANNOTAZIONI MEMO, ATTIVO YESNO)
"@
X @"
CREATE TABLE P05_MAST_TB02_ESERCIZI (
  ID_ESER COUNTER CONSTRAINT PK_ESER PRIMARY KEY,
  ID_COND LONG NOT NULL CONSTRAINT FK_ESER_COND REFERENCES P05_MAST_TB01_CONDOMINI (ID_COND),
  ANNO SHORT NOT NULL, DESCRIZIONE TEXT(120),
  DATA_INIZIO DATETIME, DATA_FINE DATETIME,
  STATO TEXT(15), NRO_RATE SHORT,
  DATA_APPROV_PREV DATETIME, DATA_APPROV_CONS DATETIME, ANNOTAZIONI MEMO,
  CONSTRAINT UQ_ESER UNIQUE (ID_COND, ANNO))
"@
X @"
CREATE TABLE P05_MAST_TB03_SOGGETTI (
  ID_SOGG COUNTER CONSTRAINT PK_SOGG PRIMARY KEY,
  COD_SOGG TEXT(20) NOT NULL CONSTRAINT UQ_SOGG UNIQUE,
  TIPO_SOGG TEXT(15), DENOMINAZIONE TEXT(150) NOT NULL,
  COGNOME TEXT(60), NOME TEXT(60), COD_FISCALE TEXT(20), PARTITA_IVA TEXT(20),
  INDIRIZZO TEXT(120), COMUNE TEXT(60), CAP TEXT(10), PROVINCIA TEXT(4),
  TELEFONO TEXT(30), CELLULARE TEXT(30), EMAIL TEXT(120), PEC TEXT(120),
  DATA_NASCITA DATETIME, COMUNE_NASCITA TEXT(60), ANNOTAZIONI MEMO, DATA_INS DATETIME)
"@
X @"
CREATE TABLE P05_MAST_TB04_UNITA (
  ID_UNITA COUNTER CONSTRAINT PK_UNITA PRIMARY KEY,
  ID_COND LONG NOT NULL CONSTRAINT FK_UNITA_COND REFERENCES P05_MAST_TB01_CONDOMINI (ID_COND),
  COD_UNITA TEXT(20) NOT NULL, SUB_NUM LONG, TORRE_SCALA TEXT(20), INTERNO TEXT(20),
  PIANO TEXT(10), TIPO_UNITA TEXT(30), FOGLIO TEXT(10), PARTICELLA TEXT(10),
  CATEGORIA_CAT TEXT(10), ANNOTAZIONI TEXT(255), ATTIVA YESNO,
  CONSTRAINT UQ_UNITA UNIQUE (ID_COND, COD_UNITA))
"@
X @"
CREATE TABLE P05_MAST_TB05_TITOLARITA (
  ID_TIT COUNTER CONSTRAINT PK_TIT PRIMARY KEY,
  ID_UNITA LONG NOT NULL CONSTRAINT FK_TIT_UNITA REFERENCES P05_MAST_TB04_UNITA (ID_UNITA),
  ID_SOGG LONG NOT NULL CONSTRAINT FK_TIT_SOGG REFERENCES P05_MAST_TB03_SOGGETTI (ID_SOGG),
  RUOLO TEXT(20) NOT NULL, QUOTA_PERC DOUBLE,
  DATA_INGRESSO DATETIME, DATA_USCITA DATETIME, ANNOTAZIONI TEXT(255))
"@
X @"
CREATE TABLE P05_MAST_TB06_TABELLE_MILL (
  ID_TAB COUNTER CONSTRAINT PK_TAB PRIMARY KEY,
  ID_COND LONG NOT NULL CONSTRAINT FK_TAB_COND REFERENCES P05_MAST_TB01_CONDOMINI (ID_COND),
  COD_TAB TEXT(20) NOT NULL, NRO_ORD SHORT, DESCRIZIONE TEXT(120),
  TIPO_TAB TEXT(15), TOT_TEORICO DOUBLE, ANNOTAZIONI TEXT(255),
  CONSTRAINT UQ_TAB UNIQUE (ID_COND, COD_TAB))
"@
X @"
CREATE TABLE P05_MAST_TB07_MILLESIMI (
  ID_MILL COUNTER CONSTRAINT PK_MILL PRIMARY KEY,
  ID_TAB LONG NOT NULL CONSTRAINT FK_MILL_TAB REFERENCES P05_MAST_TB06_TABELLE_MILL (ID_TAB),
  ID_UNITA LONG NOT NULL CONSTRAINT FK_MILL_UNITA REFERENCES P05_MAST_TB04_UNITA (ID_UNITA),
  MILLESIMI DOUBLE,
  CONSTRAINT UQ_MILL UNIQUE (ID_TAB, ID_UNITA))
"@
X @"
CREATE TABLE P05_MAST_TB08_PIANO_CONTI (
  ID_CONTO COUNTER CONSTRAINT PK_CONTO PRIMARY KEY,
  ID_ESER LONG NOT NULL CONSTRAINT FK_CONTO_ESER REFERENCES P05_MAST_TB02_ESERCIZI (ID_ESER),
  COD_CONTO TEXT(20) NOT NULL, DESCRIZIONE TEXT(150), TIPO_CONTO TEXT(1),
  GRUPPO TEXT(80), NRO_ORD SHORT,
  ID_TAB LONG CONSTRAINT FK_CONTO_TAB REFERENCES P05_MAST_TB06_TABELLE_MILL (ID_TAB),
  ANNOTAZIONI TEXT(255),
  CONSTRAINT UQ_CONTO UNIQUE (ID_ESER, COD_CONTO))
"@
X @"
CREATE TABLE P05_MAST_TB09_PREVENTIVO (
  ID_PREV COUNTER CONSTRAINT PK_PREV PRIMARY KEY,
  ID_CONTO LONG NOT NULL CONSTRAINT FK_PREV_CONTO REFERENCES P05_MAST_TB08_PIANO_CONTI (ID_CONTO),
  NRO_RIGA SHORT, DESCRIZIONE TEXT(150), IMPORTO CURRENCY, ANNOTAZIONI TEXT(255))
"@
X @"
CREATE TABLE P05_MAST_TB10_MASTRO (
  ID_MOV COUNTER CONSTRAINT PK_MOV PRIMARY KEY,
  ID_ESER LONG NOT NULL CONSTRAINT FK_MOV_ESER REFERENCES P05_MAST_TB02_ESERCIZI (ID_ESER),
  NRO_REG LONG, DATA_MOV DATETIME,
  ID_CONTO LONG NOT NULL CONSTRAINT FK_MOV_CONTO REFERENCES P05_MAST_TB08_PIANO_CONTI (ID_CONTO),
  DESCRIZIONE TEXT(255), ENTRATA CURRENCY, USCITA CURRENCY,
  ID_SOGG LONG CONSTRAINT FK_MOV_SOGG REFERENCES P05_MAST_TB03_SOGGETTI (ID_SOGG),
  ID_UNITA LONG CONSTRAINT FK_MOV_UNITA REFERENCES P05_MAST_TB04_UNITA (ID_UNITA),
  RIF_DOCUMENTO TEXT(60), CASSA_BANCA TEXT(30), ANNOTAZIONI TEXT(255))
"@
X @"
CREATE TABLE P05_MAST_TB11_SALDI_INIZIALI (
  ID_SALDO COUNTER CONSTRAINT PK_SALDO PRIMARY KEY,
  ID_ESER LONG NOT NULL CONSTRAINT FK_SALDO_ESER REFERENCES P05_MAST_TB02_ESERCIZI (ID_ESER),
  ID_SOGG LONG NOT NULL CONSTRAINT FK_SALDO_SOGG REFERENCES P05_MAST_TB03_SOGGETTI (ID_SOGG),
  SALDO CURRENCY, ANNOTAZIONI TEXT(255),
  CONSTRAINT UQ_SALDO UNIQUE (ID_ESER, ID_SOGG))
"@
X @"
CREATE TABLE P05_MAST_TB12_RIPARTO (
  ID_RIP COUNTER CONSTRAINT PK_RIP PRIMARY KEY,
  ID_ESER LONG NOT NULL, TIPO_RIP TEXT(1) NOT NULL,
  ID_CONTO LONG, ID_TAB LONG, ID_UNITA LONG, ID_SOGG LONG,
  MILLESIMI DOUBLE, FRAZ_POSSESSO DOUBLE, IMPORTO_CONTO CURRENCY, QUOTA CURRENCY,
  DATA_CALCOLO DATETIME)
"@
# indici di prestazione
X "CREATE INDEX IX_RIP_ESER ON P05_MAST_TB12_RIPARTO (ID_ESER, TIPO_RIP)"
X "CREATE INDEX IX_RIP_SOGG ON P05_MAST_TB12_RIPARTO (ID_SOGG)"
X "CREATE INDEX IX_MOV_DATA ON P05_MAST_TB10_MASTRO (ID_ESER, DATA_MOV)"
X "CREATE INDEX IX_TIT_PER ON P05_MAST_TB05_TITOLARITA (DATA_INGRESSO, DATA_USCITA)"
X "CREATE INDEX IX_UNITA_SUB ON P05_MAST_TB04_UNITA (ID_COND, SUB_NUM)"
X "CREATE INDEX IX_SOGG_DEN ON P05_MAST_TB03_SOGGETTI (DENOMINAZIONE)"
Log "Schema creato"

# valori predefiniti
foreach ($p in @(
  @('P05_MAST_TB01_CONDOMINI','ATTIVO','True'), @('P05_MAST_TB04_UNITA','ATTIVA','True'),
  @('P05_MAST_TB05_TITOLARITA','QUOTA_PERC','100'), @('P05_MAST_TB05_TITOLARITA','RUOLO','"PROPRIETARIO"'),
  @('P05_MAST_TB06_TABELLE_MILL','TOT_TEORICO','1000'), @('P05_MAST_TB06_TABELLE_MILL','TIPO_TAB','"SPECIALE"'),
  @('P05_MAST_TB08_PIANO_CONTI','TIPO_CONTO','"U"'), @('P05_MAST_TB02_ESERCIZI','STATO','"PREVENTIVO"'),
  @('P05_MAST_TB02_ESERCIZI','NRO_RATE','4'), @('P05_MAST_TB09_PREVENTIVO','IMPORTO','0'),
  @('P05_MAST_TB10_MASTRO','ENTRATA','0'), @('P05_MAST_TB10_MASTRO','USCITA','0'),
  @('P05_MAST_TB03_SOGGETTI','DATA_INS','Now()'), @('P05_MAST_TB03_SOGGETTI','TIPO_SOGG','"PERSONA"'))) {
  $db.TableDefs($p[0]).Fields($p[1]).DefaultValue = $p[2]
}
# regole di validazione
$f = $db.TableDefs('P05_MAST_TB02_ESERCIZI').Fields('STATO'); $f.ValidationRule = '"PREVENTIVO" Or "ATTIVO" Or "CHIUSO"'; $f.ValidationText = 'Stato ammesso: PREVENTIVO, ATTIVO, CHIUSO'
$f = $db.TableDefs('P05_MAST_TB08_PIANO_CONTI').Fields('TIPO_CONTO'); $f.ValidationRule = '"U" Or "E" Or "F"'; $f.ValidationText = 'Tipo conto: U=Uscita/spesa, E=Entrata/quote, F=Finanziario/saldi'
$f = $db.TableDefs('P05_MAST_TB05_TITOLARITA').Fields('RUOLO'); $f.ValidationRule = '"PROPRIETARIO" Or "USUFRUTTUARIO" Or "CONDUTTORE"'; $f.ValidationText = 'Ruolo: PROPRIETARIO, USUFRUTTUARIO, CONDUTTORE'
$f = $db.TableDefs('P05_MAST_TB06_TABELLE_MILL').Fields('TIPO_TAB'); $f.ValidationRule = '"GENERALE" Or "SPECIALE" Or "CONSUMO"'; $f.ValidationText = 'Tipo tabella: GENERALE, SPECIALE, CONSUMO'

# ---------------------------------------------------------------------
#  STAGING: copia delle tabelle sorgenti (DAO non consente query
#  tra database diversi fuori da Access)
# ---------------------------------------------------------------------
function Stage([string]$srcPath, [string]$tab) {
  $s = $dbe.OpenDatabase($srcPath, $false, $true)
  $td = $s.TableDefs($tab)
  $flds = @(); foreach ($f in $td.Fields) { if ($f.Name -match '^\w+$' -and $f.Type -in 1,2,3,4,5,6,7,8,10,12) { $flds += $f } }
  $dst = $db.CreateTableDef("STG_$tab")
  foreach ($f in $flds) {
    $nf = if ($f.Type -eq 10) { $dst.CreateField($f.Name, 10, 255) } else { $dst.CreateField($f.Name, $f.Type) }
    $nf.Required = $false; if ($f.Type -in 10,12) { $nf.AllowZeroLength = $true }
    $dst.Fields.Append($nf)
  }
  $db.TableDefs.Append($dst)
  $rs = $s.OpenRecordset("SELECT * FROM [$tab]", 4)  # snapshot
  $cols = ($flds | ForEach-Object { '[' + $_.Name + ']' }) -join ','
  $inv = [Globalization.CultureInfo]::InvariantCulture
  $n = 0
  while (-not $rs.EOF) {
    $vals = foreach ($f in $flds) {
      $v = $rs.Fields.Item($f.Name).Value
      if ($null -eq $v -or $v -is [DBNull]) { 'Null' }
      elseif ($v -is [string]) { "'" + $v.Replace("'", "''") + "'" }
      elseif ($v -is [bool]) { if ($v) { 'True' } else { 'False' } }
      elseif ($v -is [datetime]) { '#' + $v.ToString('MM\/dd\/yyyy HH:mm:ss', $inv) + '#' }
      else { ([double]$v).ToString('R', $inv) }
    }
    $db.Execute("INSERT INTO [STG_$tab] ($cols) VALUES (" + ($vals -join ',') + ")", 128); $n++
    $rs.MoveNext()
  }
  $rs.Close(); $s.Close()
  Log "  staging STG_$tab : $n righe"
}
Stage $GIUR  'GIUR_Tb01_PARAMETRI_CONDOMINIO'
Stage $ANAGR 'ANAGR_TB01_PROPRIETARI'
Stage $ANAGR 'ANAGR_Tb03_LOCAZIONI'
Stage $ANAGR 'LeTorri_Tb01_RipartoConsuntivo'
Stage $ANAGR 'LeTorri_Tb10_MILLESIMI_PREV_2023'
Stage $PREV  'PREV_TB25_RIPARTO_PREV_MATTEI_2023'

# ---------------------------------------------------------------------
#  MIGRAZIONE
# ---------------------------------------------------------------------
# 1. Condomini --------------------------------------------------------
X @"
INSERT INTO P05_MAST_TB01_CONDOMINI (COD_COND, DENOMINAZIONE, INDIRIZZO, CITTA, CAP, COD_FISCALE, IBAN, ATTIVO)
SELECT Trim(CODCOND_s), Trim(DENOM_s), Trim(INDIR_s), Trim(CITTA_s), Trim(CAAP_s), Trim(CF_), Trim(COORD_BANC_INT_s), True
FROM STG_GIUR_Tb01_PARAMETRI_CONDOMINIO
"@
X "UPDATE P05_MAST_TB01_CONDOMINI SET DENOMINAZIONE='Condominio Via Fantinoli, 66', INDIRIZZO='Via Fantinoli, 66' WHERE COD_COND='FANT66'"
X "UPDATE P05_MAST_TB01_CONDOMINI SET COD_FISCALE='90033090581' WHERE COD_COND='FANT66'"
Log ("Condomini: " + (N "SELECT COUNT(*) FROM P05_MAST_TB01_CONDOMINI"))

# 2. Esercizi storici (GIUR_Tb02) + esercizi correnti -------------------
$src = $dbe.OpenDatabase($GIUR, $false, $true)
$rs = $src.OpenRecordset("SELECT DISTINCT Trim(CODCOND_s) AS C, ANNOESERC_i AS A, DATAINIZIO_s AS DI, DATAFINE_s AS DF, GESTIONE_s AS G FROM GIUR_Tb02_PARAMETRI_GENERALI ORDER BY 1,2")
$seen = @{}
$it = [Globalization.CultureInfo]::GetCultureInfo('it-IT')
while (-not $rs.EOF) {
  $c = [string]$rs.Fields('C').Value; $a = $rs.Fields('A').Value
  $k = "$c|$a"
  if (-not $seen.ContainsKey($k) -and $c) {
    $idc = N "SELECT ID_COND FROM P05_MAST_TB01_CONDOMINI WHERE COD_COND='$c'"
    if ($idc) {
      $seen[$k] = 1
      $di = [datetime]::ParseExact([string]$rs.Fields('DI').Value, 'dd/MM/yyyy', $it)
      $df = [datetime]::ParseExact([string]$rs.Fields('DF').Value, 'dd/MM/yyyy', $it)
      $stato = if ($a -lt 2022) { 'CHIUSO' } else { 'PREVENTIVO' }
      X ("INSERT INTO P05_MAST_TB02_ESERCIZI (ID_COND, ANNO, DESCRIZIONE, DATA_INIZIO, DATA_FINE, STATO, NRO_RATE, ANNOTAZIONI) VALUES ({0},{1},'Gestione {2}',#{3:MM/dd/yyyy}#,#{4:MM/dd/yyyy}#,'{5}',4,'Importato da GIUR_Tb02_PARAMETRI_GENERALI')" -f $idc, $a, $rs.Fields('G').Value, $di, $df, $stato)
    }
  }
  $rs.MoveNext()
}
$rs.Close(); $src.Close()
$idLT = N "SELECT ID_COND FROM P05_MAST_TB01_CONDOMINI WHERE COD_COND='LETORRI'"
$idLQ = N "SELECT ID_COND FROM P05_MAST_TB01_CONDOMINI WHERE COD_COND='LAQUERCIA'"
X "INSERT INTO P05_MAST_TB02_ESERCIZI (ID_COND, ANNO, DESCRIZIONE, DATA_INIZIO, DATA_FINE, STATO, NRO_RATE, ANNOTAZIONI) VALUES ($idLT, 2022, 'Gestione ordinaria 1 gennaio 2022 - 31 dicembre 2022', #01/01/2022#, #12/31/2022#, 'ATTIVO', 4, 'Mastro importato da CONS_TB09_MASTRO')"
X "INSERT INTO P05_MAST_TB02_ESERCIZI (ID_COND, ANNO, DESCRIZIONE, DATA_INIZIO, DATA_FINE, STATO, NRO_RATE, ANNOTAZIONI) VALUES ($idLT, 2023, 'Preventivo Spese Gestione 1 gennaio 2023 - 31 dicembre 2023', #01/01/2023#, #12/31/2023#, 'PREVENTIVO', 4, 'Preventivo importato da PREV_TB09_PREVENTIVO')"
$idE22 = N "SELECT ID_ESER FROM P05_MAST_TB02_ESERCIZI WHERE ID_COND=$idLT AND ANNO=2022"
$idE23 = N "SELECT ID_ESER FROM P05_MAST_TB02_ESERCIZI WHERE ID_COND=$idLT AND ANNO=2023"
Log ("Esercizi: " + (N "SELECT COUNT(*) FROM P05_MAST_TB02_ESERCIZI"))

# 3. Soggetti (anagrafica master di tutti i proprietari) -----------------
X @"
INSERT INTO P05_MAST_TB03_SOGGETTI (COD_SOGG, TIPO_SOGG, DENOMINAZIONE, COGNOME, NOME, INDIRIZZO, COMUNE, CAP, TELEFONO, CELLULARE, DATA_NASCITA, COMUNE_NASCITA, ANNOTAZIONI, DATA_INS)
SELECT Trim(CODPROPR_s),
  IIf(DENOMINAZIONE_s Like '*s.r.l*' Or DENOMINAZIONE_s Like '*srl*' Or DENOMINAZIONE_s Like '*s.a.s*' Or DENOMINAZIONE_s Like '*s.p.a*' Or DENOMINAZIONE_s Like '*IMMOBILIARE*' Or DENOMINAZIONE_s Like '*CONSORZIO*' Or DENOMINAZIONE_s Like '*HOLDING*' Or DENOMINAZIONE_s Like '*GRUPPO*','SOCIETA','PERSONA'),
  Trim(DENOMINAZIONE_s), COGNOME_s, NOME_s, Trim(INDIRIZZO_s & ' ' & IIf(NRO_CIVICO_i Is Null,'',NRO_CIVICO_i)), COMUNE_RES_s, CAAP_RES_s, TELEF_s, CELL_s, DATA_NASC_d, COMUNE_NASC_s, NOTE_BREVI_s, Now()
FROM STG_ANAGR_TB01_PROPRIETARI
"@
# conduttori (locatari) come soggetti
$src = $dbe.OpenDatabase($ANAGR, $false, $true)
$rs = $src.OpenRecordset("SELECT DISTINCT Trim(LOCATARIO_s) AS L FROM ANAGR_Tb03_LOCAZIONI WHERE LOCATARIO_s Is Not Null")
$n = 0
while (-not $rs.EOF) {
  $n++; $nm = ([string]$rs.Fields('L').Value).Replace("'", "''")
  X ("INSERT INTO P05_MAST_TB03_SOGGETTI (COD_SOGG, TIPO_SOGG, DENOMINAZIONE, ANNOTAZIONI, DATA_INS) VALUES ('COND_{0:00}','SOCIETA','{1}','Conduttore importato da ANAGR_Tb03_LOCAZIONI',Now())" -f $n, $nm)
  $rs.MoveNext()
}
$rs.Close(); $src.Close()
Log ("Soggetti: " + (N "SELECT COUNT(*) FROM P05_MAST_TB03_SOGGETTI"))

# 4. Tabelle millesimali ---------------------------------------------------
$tabLT = @(
  # COD, ORD, DESCRIZIONE, TIPO, colonna, sorgente (R=riparto consuntivo, T=Tb10 millesimi 2023)
  @('T01', 1, 'Tabella 1 - Proprieta Generale (millesimi generali)', 'GENERALE', 'MILL_PROP_GEN_dbl', 'R'),
  @('T02A', 2, 'Tabella 2A - Proprieta Generale Torre A', 'SPECIALE', 'MILL_PROP_GEN_TORRE_A_dbl', 'R'),
  @('T02B', 3, 'Tabella 2B - Proprieta Generale Torre B', 'SPECIALE', 'MILL_PROP_GEN_TORRE_B_dbl', 'T'),
  @('T03A', 4, 'Tabella 3A - Scale e Ascensori Torre A', 'SPECIALE', 'MILL_SCALA_ASCENSORE_TORRE_A_dbl', 'T'),
  @('T03B', 5, 'Tabella 3B - Scale e Ascensori Torre B', 'SPECIALE', 'MILL_SCALA_ASCENSORE_TORRE_B_dbl', 'T'),
  @('T_NEG', 6, 'Tabella Piazzale interno Negozi (47,09)', 'SPECIALE', 'MILL_PIAZZALE_INT_NEG_dbl', 'R'),
  @('T_UFF', 7, 'Tabella Piazzale interno Uffici (52,91)', 'SPECIALE', 'MILL_PIAZZALE_INT_UFF_dbl', 'T'),
  @('T_BOX', 8, 'Tabella Autorimessa - Posti auto interni e Box', 'SPECIALE', 'MILL_BOX_dbl', 'T'),
  @('T_IDR', 9, 'Tabella Servizio Idrico Integrato (predisposta a consumo)', 'CONSUMO', '', '')
)
foreach ($t in $tabLT) {
  X ("INSERT INTO P05_MAST_TB06_TABELLE_MILL (ID_COND, COD_TAB, NRO_ORD, DESCRIZIONE, TIPO_TAB, TOT_TEORICO, ANNOTAZIONI) VALUES ({0},'{1}',{2},'{3}','{4}',1000,'{5}')" -f $idLT, $t[0], $t[1], $t[2].Replace('Proprieta','Propriet' + [char]0xE0), $t[3], $(if ($t[4]) { "Origine: $($t[4]) da " + $(if ($t[5] -eq 'R') { 'LeTorri_Tb01_RipartoConsuntivo' } else { 'LeTorri_Tb10_MILLESIMI_PREV_2023' }) } else { 'Da compilare con i consumi' }))
}
# tabella generale per gli altri condomini
X "INSERT INTO P05_MAST_TB06_TABELLE_MILL (ID_COND, COD_TAB, NRO_ORD, DESCRIZIONE, TIPO_TAB, TOT_TEORICO) SELECT ID_COND, 'T01', 1, 'Tabella 1 - Millesimi generali di propriet$([char]0xE0)', 'GENERALE', 1000 FROM P05_MAST_TB01_CONDOMINI WHERE ID_COND<>$idLT"
Log ("Tabelle millesimali: " + (N "SELECT COUNT(*) FROM P05_MAST_TB06_TABELLE_MILL"))

# 5. Unita immobiliari LE TORRI ----------------------------------------------
X @"
INSERT INTO P05_MAST_TB04_UNITA (ID_COND, COD_UNITA, SUB_NUM, TORRE_SCALA, INTERNO, TIPO_UNITA, ANNOTAZIONI, ATTIVA)
SELECT $idLT, UCase(Trim(r.SUB_s)), Val(r.SUB_s), r.TORRE_s, r.INTERNO_s, r.TIPO_s,
  IIf(r.SUB_s Like '*bis*', 'Riga riparto intestata a: ' & r.CONDOMINI_s, Null), True
FROM STG_LeTorri_Tb01_RipartoConsuntivo AS r
WHERE Trim(r.SUB_s & '')<>''
"@
X @"
INSERT INTO P05_MAST_TB04_UNITA (ID_COND, COD_UNITA, SUB_NUM, TORRE_SCALA, INTERNO, TIPO_UNITA, ANNOTAZIONI, ATTIVA)
SELECT DISTINCT $idLT, UCase(Trim(t.SUB_s)), Val(t.SUB_s), t.TORRE_s, t.INTERNO_s, t.TIPO_s, 'Intestazione: ' & t.CONDOMINI_s, True
FROM STG_LeTorri_Tb10_MILLESIMI_PREV_2023 AS t
WHERE Trim(t.SUB_s & '')<>'' AND UCase(Trim(t.SUB_s)) NOT IN (SELECT COD_UNITA FROM P05_MAST_TB04_UNITA WHERE ID_COND=$idLT)
"@
# titolarita proprietari LE TORRI
X @"
INSERT INTO P05_MAST_TB05_TITOLARITA (ID_UNITA, ID_SOGG, RUOLO, QUOTA_PERC, ANNOTAZIONI)
SELECT u.ID_UNITA, s.ID_SOGG, 'PROPRIETARIO', 100, 'Importato da riparto consuntivo'
FROM (STG_LeTorri_Tb01_RipartoConsuntivo AS r
  INNER JOIN P05_MAST_TB04_UNITA AS u ON UCase(Trim(r.SUB_s)) = u.COD_UNITA)
  INNER JOIN P05_MAST_TB03_SOGGETTI AS s ON Trim(r.CODPROPR_s) = s.COD_SOGG
WHERE u.ID_COND=$idLT
"@
# Le 4 unita *_BIS presenti solo in Tb10 (AUTOSTERN, millesimi a zero) restano senza titolare:
# sono evidenziate nel controllo quadrature.
# conduttori
X @"
INSERT INTO P05_MAST_TB05_TITOLARITA (ID_UNITA, ID_SOGG, RUOLO, QUOTA_PERC, ANNOTAZIONI)
SELECT u.ID_UNITA, s.ID_SOGG, 'CONDUTTORE', 100, 'Locazione - proprietario ' & l.CODPROPR_s
FROM (STG_ANAGR_Tb03_LOCAZIONI AS l
  INNER JOIN P05_MAST_TB04_UNITA AS u ON CStr(l.SUB_i) = u.COD_UNITA)
  INNER JOIN P05_MAST_TB03_SOGGETTI AS s ON Trim(l.LOCATARIO_s) = s.DENOMINAZIONE
WHERE u.ID_COND=$idLT AND l.SUB_i Is Not Null
"@
# millesimi LE TORRI per tabella
foreach ($t in $tabLT) {
  if (-not $t[4]) { continue }
  $idt = N "SELECT ID_TAB FROM P05_MAST_TB06_TABELLE_MILL WHERE ID_COND=$idLT AND COD_TAB='$($t[0])'"
  $col = $t[4]
  if ($t[5] -eq 'R') {
    X @"
INSERT INTO P05_MAST_TB07_MILLESIMI (ID_TAB, ID_UNITA, MILLESIMI)
SELECT $idt, u.ID_UNITA, Sum(IIf(r.$col Is Null,0,r.$col))
FROM STG_LeTorri_Tb01_RipartoConsuntivo AS r INNER JOIN P05_MAST_TB04_UNITA AS u ON UCase(Trim(r.SUB_s)) = u.COD_UNITA
WHERE u.ID_COND=$idLT GROUP BY u.ID_UNITA HAVING Sum(IIf(r.$col Is Null,0,r.$col))<>0
"@
  } else {
    # Tb10 (2023); valori anomali (>1000, es. 3936 invece di 3,936) presi dal riparto consuntivo
    X @"
INSERT INTO P05_MAST_TB07_MILLESIMI (ID_TAB, ID_UNITA, MILLESIMI)
SELECT $idt, u.ID_UNITA, First(IIf(IIf(t.$col Is Null,0,t.$col)>1000, (SELECT TOP 1 r.$col FROM STG_LeTorri_Tb01_RipartoConsuntivo AS r WHERE UCase(Trim(r.SUB_s))=u.COD_UNITA), IIf(t.$col Is Null,0,t.$col)))
FROM STG_LeTorri_Tb10_MILLESIMI_PREV_2023 AS t INNER JOIN P05_MAST_TB04_UNITA AS u ON UCase(Trim(t.SUB_s)) = u.COD_UNITA
WHERE u.ID_COND=$idLT AND IIf(t.$col Is Null,0,t.$col)<>0 GROUP BY u.ID_UNITA, u.COD_UNITA
"@
  }
  Log ("  {0}: righe {1}, totale {2}" -f $t[0], (N "SELECT COUNT(*) FROM P05_MAST_TB07_MILLESIMI WHERE ID_TAB=$idt"), (N "SELECT Round(Sum(MILLESIMI),4) FROM P05_MAST_TB07_MILLESIMI WHERE ID_TAB=$idt"))
}

# 6. LA QUERCIA: una unita per proprietario con i millesimi generali --------
$src = $dbe.OpenDatabase($ANAGR, $false, $true)
$rs = $src.OpenRecordset("SELECT CODPROPR_s, NROSOGG_i, MILL_TOTALI_dbl FROM ANAGR_TB01_PROPRIETARI WHERE CODCOND_s='LaQuercia' ORDER BY NROSOGG_i")
$idtLQ = N "SELECT ID_TAB FROM P05_MAST_TB06_TABELLE_MILL WHERE ID_COND=$idLQ AND COD_TAB='T01'"
while (-not $rs.EOF) {
  $nro = $rs.Fields('NROSOGG_i').Value; $cp = $rs.Fields('CODPROPR_s').Value; $mil = [double]$rs.Fields('MILL_TOTALI_dbl').Value
  X "INSERT INTO P05_MAST_TB04_UNITA (ID_COND, COD_UNITA, SUB_NUM, TORRE_SCALA, INTERNO, TIPO_UNITA, ATTIVA, ANNOTAZIONI) VALUES ($idLQ, '$nro', $nro, 'A', '$nro', 'Abitazione', True, 'Unita creata dai millesimi totali del proprietario')"
  $idu = N "SELECT ID_UNITA FROM P05_MAST_TB04_UNITA WHERE ID_COND=$idLQ AND COD_UNITA='$nro'"
  X "INSERT INTO P05_MAST_TB05_TITOLARITA (ID_UNITA, ID_SOGG, RUOLO, QUOTA_PERC) SELECT $idu, ID_SOGG, 'PROPRIETARIO', 100 FROM P05_MAST_TB03_SOGGETTI WHERE COD_SOGG='$cp'"
  X ("INSERT INTO P05_MAST_TB07_MILLESIMI (ID_TAB, ID_UNITA, MILLESIMI) VALUES ($idtLQ, $idu, {0})" -f $mil.ToString([Globalization.CultureInfo]::InvariantCulture))
  $rs.MoveNext()
}
$rs.Close(); $src.Close()
Log ("Unita: " + (N "SELECT COUNT(*) FROM P05_MAST_TB04_UNITA") + "  Titolarita: " + (N "SELECT COUNT(*) FROM P05_MAST_TB05_TITOLARITA") + "  Millesimi: " + (N "SELECT COUNT(*) FROM P05_MAST_TB07_MILLESIMI"))

# 7. Piano dei conti LE TORRI 2022 e 2023 ------------------------------------
#   COD, DESCRIZIONE, TIPO, GRUPPO, TABELLA
$piano = @(
  @('0',   'Saldi iniziali conti correnti', 'F', '00 - Movimenti finanziari', ''),
  @('1',   'Assicurazione fabbricati', 'U', '01 - Spese generali', 'T01'),
  @('2',   'Compenso Amministratore', 'U', '01 - Spese generali', 'T01'),
  @('3',   'Consulenza fiscale e tributaria - Mod. 770', 'U', '01 - Spese generali', 'T01'),
  @('4',   'Spese gestionali e cancelleria', 'U', '01 - Spese generali', 'T01'),
  @('5',   'Spese bancarie', 'U', '01 - Spese generali', 'T01'),
  @('6',   'Manutenzione Proprieta Generale', 'U', '02 - Manutenzione Proprieta Generale', 'T01'),
  @('7',   'Manutenzione Area Verde', 'U', '02 - Manutenzione Proprieta Generale', 'T01'),
  @('8',   'Manutenzione Estintori e Impianto antincendio', 'U', '02 - Manutenzione Proprieta Generale', 'T01'),
  @('11',  'Manutenzione Rete Fognaria', 'U', '02 - Manutenzione Proprieta Generale', 'T01'),
  @('12A', 'Manutenzione Proprieta Torre A', 'U', '03 - Manutenzione Proprieta Torre A', 'T02A'),
  @('12B', 'Manutenzione Proprieta Torre B', 'U', '04 - Manutenzione Proprieta Torre B', 'T02B'),
  @('14A', 'Energia Elettrica Torre A', 'U', '05 - Spese Gestione Torre A', 'T03A'),
  @('15A', 'Manutenzione Ascensore Torre A', 'U', '05 - Spese Gestione Torre A', 'T03A'),
  @('16A', 'Servizi di Pulizie Torre A', 'U', '05 - Spese Gestione Torre A', 'T03A'),
  @('17B', 'Energia Elettrica Torre B', 'U', '06 - Spese Gestione Torre B', 'T03B'),
  @('18B', 'Manutenzione Ascensore Torre B', 'U', '06 - Spese Gestione Torre B', 'T03B'),
  @('19B', 'Servizi di Pulizie Torre B', 'U', '06 - Spese Gestione Torre B', 'T03B'),
  @('21',  'Energia Elettrica Autorimessa', 'U', '07 - Spese Gestione Autorimessa', 'T_BOX'),
  @('22',  'Spese Gestione Precedente Autorimessa', 'U', '11 - Spese Gestione Precedente Autorimessa', 'T_BOX'),
  @('24',  'Manutenzione Autorimessa Box e P.A.', 'U', '07 - Spese Gestione Autorimessa', 'T_BOX'),
  @('28',  'Spese Gestione Precedente Proprieta Generale', 'U', '08 - Spese Gestione Precedente Proprieta Generale', 'T01'),
  @('31',  'Spese Gestione Precedente Torre A', 'U', '09 - Spese Gestione Precedente Torre A', 'T03A'),
  @('32',  'Spese Gestione Precedente Torre B', 'U', '10 - Spese Gestione Precedente Torre B', 'T03B'),
  @('37',  'Servizio Idrico Integrato (canoni e fatture)', 'U', '12 - Servizio Idrico Integrato', 'T_IDR'),
  @('38',  'Lettura ed elaborazione consumi idrici', 'U', '12 - Servizio Idrico Integrato', 'T_IDR'),
  @('40',  'Registrazione quote da gestione precedente', 'E', '20 - Entrate', ''),
  @('41',  'Rettifica registrazione quote', 'E', '20 - Entrate', ''),
  @('42',  'Quote residue gestioni precedenti / altre entrate', 'E', '20 - Entrate', ''),
  @('43',  'Quote ordinarie gestione corrente', 'E', '20 - Entrate', ''),
  @('44',  'Quote straordinarie (lavori fognatura)', 'E', '20 - Entrate', '')
)
$a = [char]0xE0
foreach ($e in @($idE22, $idE23)) {
  $ord = 0
  foreach ($p in $piano) {
    $ord++
    $desc = $p[1].Replace('Proprieta', "Propriet$a"); $grp = $p[3].Replace('Proprieta', "Propriet$a")
    $tab = if ($p[4]) { "(SELECT ID_TAB FROM P05_MAST_TB06_TABELLE_MILL WHERE ID_COND=$idLT AND COD_TAB='$($p[4])')" } else { 'Null' }
    X "INSERT INTO P05_MAST_TB08_PIANO_CONTI (ID_ESER, COD_CONTO, DESCRIZIONE, TIPO_CONTO, GRUPPO, NRO_ORD, ID_TAB) SELECT $e, '$($p[0])', '$desc', '$($p[2])', '$grp', $ord, $tab FROM P05_MAST_TB01_CONDOMINI WHERE ID_COND=$idLT"
  }
}
Log ("Piano dei conti: " + (N "SELECT COUNT(*) FROM P05_MAST_TB08_PIANO_CONTI"))

# 8. Preventivo LE TORRI 2023 -----------------------------------------------------
$map = @{ 'ASSI'='1'; 'AMMI'='2'; '770'='3'; 'CANC'='4'; 'BANC'='5'; 'MAN_GEN'='6'; 'MAN_VERD'='7'; 'MAN_EST'='8'; 'MAN_FOGN'='11';
          'MAN_TORRE_A'='12A'; 'MAN_TORRE_B'='12B'; 'ENEL_TORRE_A'='14A'; 'MAN_ASC_TORRE_A'='15A'; 'PULI_TORRE_A'='16A';
          'ENEL_TORRE_B'='17B'; 'MAN_ASC_TORRE_B'='18B'; 'PULI_TORRE_B'='19B'; 'ENEL_BOX'='21'; 'MAN_BOX'='24';
          'SPES_PREC_PROP_GEN'='28'; 'SPES_PREC_TORRE_A'='31'; 'SPES_PREC_TORRE_B'='32'; 'SPES_PREC_BOX'='22'; 'SPES_SERV_IDRIC'='37' }
$src = $dbe.OpenDatabase($PREV, $false, $true)
$rs = $src.OpenRecordset("SELECT NRO_i, COD_VOCE_PREV_s, VOCE_PREVENTIVO_s, IMPORTO_PREVENTIVO_dbl FROM PREV_TB09_PREVENTIVO WHERE CODCOND_s='LETORRI' AND ANNO_i=2023 ORDER BY NRO_i")
while (-not $rs.EOF) {
  $v = [string]$rs.Fields('COD_VOCE_PREV_s').Value; $d = ([string]$rs.Fields('VOCE_PREVENTIVO_s').Value).Replace("'", "''")
  $c = $map[$v]; if ($d -like '*Lettura*') { $c = '38' }
  $imp = ([double]$rs.Fields('IMPORTO_PREVENTIVO_dbl').Value).ToString([Globalization.CultureInfo]::InvariantCulture)
  X "INSERT INTO P05_MAST_TB09_PREVENTIVO (ID_CONTO, NRO_RIGA, DESCRIZIONE, IMPORTO) SELECT ID_CONTO, $($rs.Fields('NRO_i').Value), '$d', $imp FROM P05_MAST_TB08_PIANO_CONTI WHERE ID_ESER=$idE23 AND COD_CONTO='$c'"
  $rs.MoveNext()
}
$rs.Close(); $src.Close()
Log ("Preventivo 2023: righe " + (N "SELECT COUNT(*) FROM P05_MAST_TB09_PREVENTIVO") + " totale " + (N "SELECT Sum(IMPORTO) FROM P05_MAST_TB09_PREVENTIVO"))

# 9. Mastro LE TORRI 2022 -----------------------------------------------------------
$tipi = @{}; foreach ($p in $piano) { $tipi[$p[0]] = $p[2] }
$src = $dbe.OpenDatabase($CONS, $false, $true)
$rs = $src.OpenRecordset("SELECT ID_MOV, DATA_d, COD_MASTR_s, TIPO_OPERAZION_s, ENTRATE_dbl FROM CONS_TB09_MASTRO ORDER BY DATA_d, ID_MOV")
$nreg = 0; $nsog = 0
$rx = [regex]'(?i)\bSub\.?\s*(\d+)'
while (-not $rs.EOF) {
  $nreg++
  $cod = ([string]$rs.Fields('COD_MASTR_s').Value).Replace("`t", '').Trim()
  $desc = (([string]$rs.Fields('TIPO_OPERAZION_s').Value) -replace '\s+', ' ').Trim()
  $imp = [double]$rs.Fields('ENTRATE_dbl').Value
  $tipo = $tipi[$cod]
  if (-not $tipo) { Log "  conto mastro sconosciuto '$cod' -> riga $nreg"; $rs.MoveNext(); continue }
  $ent = 0; $usc = 0
  if ($tipo -eq 'U' -or $cod -eq '41') { $usc = $imp } else { $ent = $imp }
  $sogg = 'Null'; $uni = 'Null'
  if ($tipo -eq 'E') {
    $m = $rx.Match($desc)
    if ($m.Success) {
      $sub = $m.Groups[1].Value
      $idu = N "SELECT ID_UNITA FROM P05_MAST_TB04_UNITA WHERE ID_COND=$idLT AND COD_UNITA='$sub'"
      if ($idu) {
        $uni = $idu
        $s = N "SELECT TOP 1 ID_SOGG FROM P05_MAST_TB05_TITOLARITA WHERE ID_UNITA=$idu AND RUOLO='PROPRIETARIO'"
        if ($s) { $sogg = $s; $nsog++ }
      }
    }
  }
  $dt = [datetime]$rs.Fields('DATA_d').Value
  $inv = [Globalization.CultureInfo]::InvariantCulture
  X ("INSERT INTO P05_MAST_TB10_MASTRO (ID_ESER, NRO_REG, DATA_MOV, ID_CONTO, DESCRIZIONE, ENTRATA, USCITA, ID_SOGG, ID_UNITA, ANNOTAZIONI) SELECT $idE22, $nreg, #{0:MM/dd/yyyy}#, ID_CONTO, '{1}', {2}, {3}, $sogg, $uni, 'Import CONS_TB09_MASTRO ID {4}' FROM P05_MAST_TB08_PIANO_CONTI WHERE ID_ESER=$idE22 AND COD_CONTO='$cod'" -f $dt, $desc.Replace("'", "''"), $ent.ToString($inv), $usc.ToString($inv), $rs.Fields('ID_MOV').Value)
  $rs.MoveNext()
}
$rs.Close(); $src.Close()
Log ("Mastro 2022: movimenti " + (N "SELECT COUNT(*) FROM P05_MAST_TB10_MASTRO") + " (versamenti collegati al condomino: $nsog)  entrate " + (N "SELECT Sum(ENTRATA) FROM P05_MAST_TB10_MASTRO") + "  uscite " + (N "SELECT Sum(USCITA) FROM P05_MAST_TB10_MASTRO"))

# 10. Saldi iniziali 2023 dal riparto preventivo Mattei (saldo gestione 2022) ----------
X @"
INSERT INTO P05_MAST_TB11_SALDI_INIZIALI (ID_ESER, ID_SOGG, SALDO, ANNOTAZIONI)
SELECT $idE23, s.ID_SOGG, -Sum(IIf(r.RIPART_SAL_GEST_2022_dbl Is Null,0,r.RIPART_SAL_GEST_2022_dbl)), 'Saldo gestione 2022 da riparto Mattei 2023 (segno invertito: + = debito)'
FROM STG_PREV_TB25_RIPARTO_PREV_MATTEI_2023 AS r INNER JOIN P05_MAST_TB03_SOGGETTI AS s ON Trim(r.CODPROPR_s)=s.COD_SOGG
GROUP BY s.ID_SOGG HAVING Sum(IIf(r.RIPART_SAL_GEST_2022_dbl Is Null,0,r.RIPART_SAL_GEST_2022_dbl))<>0
"@
Log ("Saldi iniziali 2023: " + (N "SELECT COUNT(*) FROM P05_MAST_TB11_SALDI_INIZIALI") + " totale " + (N "SELECT Sum(SALDO) FROM P05_MAST_TB11_SALDI_INIZIALI"))

# pulizia staging
$stg = @(); foreach ($t in $db.TableDefs) { if ($t.Name -like 'STG_*') { $stg += $t.Name } }
foreach ($t in $stg) { $db.TableDefs.Delete($t) }
# Description di ogni tabella (97_REGOLE\NOMI.md, sezione 5)
foreach ($t in $db.TableDefs) {
  if ($t.Name -notlike 'P05_MAST_TB*') { continue }
  $d = 'Tabella ' + ($t.Name.Substring(14) -replace '_', ' ') + ' del MASTER condominio (back-end)'
  try { $t.Properties.Item('Description').Value = $d } catch { $t.Properties.Append($t.CreateProperty('Description', 10, $d)) }
}
$db.Close()
# compattazione
$tmp = $BE + '.tmp'; if (Test-Path $tmp) { Remove-Item $tmp }
$dbe.CompactDatabase($BE, $tmp); Remove-Item $BE; Move-Item $tmp $BE
Log "Back-end completato: $BE"

# tabella a consumo acqua (T_IDR) da elaborato servizio idrico
$acqua = Join-Path $PSScriptRoot '03_CARICA_ACQUA.ps1'
if (Test-Path $acqua) { & $acqua | ForEach-Object { Log $_ } }
