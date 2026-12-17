Option Compare Database
Option Explicit
' =====================================================================
'  P05_MAST_TB00_Mdl_02_COSTRUZIONE  -  Generatore del front-end MASTER
'  Crea: tabella parametri locale, query, maschere, report, avvio.
'  Si esegue con  CostruisciTutto()  (back-end nella cartella del front-end, log in 05_COND\LOG\MAST)
'  (rigenerabile in qualsiasi momento: gli oggetti vengono ricreati)
' =====================================================================

Private mLog As String
Private mStep As String

Private Const C_BLU As Long = 8210719      ' RGB(31,73,125)
Private Const C_AZZ As Long = 16247773     ' RGB(221,235,247)
Private Const C_BIANCO As Long = 16777215
Private Const C_GRIGIO As Long = 15921906  ' RGB(242,242,242)

Private Function cm(ByVal x As Double) As Long
    cm = CLng(x * 567)
End Function

Private Sub Passo(ByVal s As String)
    mStep = s
    L "> " & s
End Sub

Private Sub L(ByVal s As String)
    Dim n As Integer
    n = FreeFile
    Open mLog For Append As #n
    Print #n, Format(Now, "hh:nn:ss") & " " & s
    Close #n
End Sub

' =====================================================================
Public Function CostruisciTutto() As String
    Dim bePath As String
    On Error GoTo ERR_
    bePath = CurrentProject.Path & "\" & BE_NOME
    mLog = CurrentProject.Path & "\..\..\LOG\MAST\frontend.log"   ' 05_COND\LOG\MAST, creata da 02_CREA_FRONTEND.ps1
    DoCmd.SetWarnings False
    mStep = "collegamenti": CollegaTabelle bePath
    mStep = "parametri": CreaParametri
    mStep = "query": CreaQuery
    mStep = "maschere": CreaMaschere
    mStep = "report": CreaReport
    mStep = "descrizioni": Descrizioni
    mStep = "avvio": ImpostaAvvio
    Application.Echo True
    DoCmd.SetWarnings True
    L "COSTRUZIONE COMPLETATA"
    CostruisciTutto = "OK"
    Exit Function
ERR_:
    Application.Echo True
    Dim nErr As Long, dErr As String
    nErr = Err.Number: dErr = Err.Description
    On Error Resume Next
    Do While Forms.Count > 0: DoCmd.Close acForm, Forms(0).Name, acSaveNo: Loop
    Do While Reports.Count > 0: DoCmd.Close acReport, Reports(0).Name, acSaveNo: Loop
    Err.Number = nErr: Err.Description = dErr
    L "ERRORE [" & mStep & "] " & Err.Number & ": " & Err.Description
    CostruisciTutto = "ERRORE [" & mStep & "] " & Err.Number & ": " & Err.Description
End Function

' ---------------------------------------------------------------------
Private Sub CollegaTabelle(ByVal be As String)
    Dim t As Variant, db As DAO.Database
    Set db = CurrentDb
    For Each t In Array("P05_MAST_TB01_CONDOMINI", "P05_MAST_TB02_ESERCIZI", "P05_MAST_TB03_SOGGETTI", "P05_MAST_TB04_UNITA", "P05_MAST_TB05_TITOLARITA", _
                        "P05_MAST_TB06_TABELLE_MILL", "P05_MAST_TB07_MILLESIMI", "P05_MAST_TB08_PIANO_CONTI", "P05_MAST_TB09_PREVENTIVO", _
                        "P05_MAST_TB10_MASTRO", "P05_MAST_TB11_SALDI_INIZIALI", "P05_MAST_TB12_RIPARTO")
        On Error Resume Next
        DoCmd.DeleteObject acTable, t
        On Error GoTo 0
        DoCmd.TransferDatabase acLink, "Microsoft Access", be, acTable, t, t
    Next
    L "Tabelle collegate"
End Sub

Private Sub CreaParametri()
    On Error Resume Next
    DoCmd.DeleteObject acTable, "P05_MAST_TB13_PARAMETRI"
    On Error GoTo 0
    CurrentDb.Execute "CREATE TABLE P05_MAST_TB13_PARAMETRI (ID LONG CONSTRAINT PK_PAR PRIMARY KEY, ID_COND LONG, ID_ESER LONG)"
    CurrentDb.Execute "INSERT INTO P05_MAST_TB13_PARAMETRI (ID, ID_COND, ID_ESER) " & _
        "SELECT 1, c.ID_COND, (SELECT TOP 1 e.ID_ESER FROM P05_MAST_TB02_ESERCIZI AS e WHERE e.ID_COND=c.ID_COND ORDER BY e.ANNO DESC) " & _
        "FROM P05_MAST_TB01_CONDOMINI AS c WHERE c.COD_COND='LETORRI'"
    L "Parametri creati"
End Sub

' =====================================================================
'  QUERY
' =====================================================================
Private Sub Q(ByVal nome As String, ByVal sql As String)
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    db.QueryDefs.Delete nome
    On Error GoTo 0
    mStep = "query " & nome
    db.CreateQueryDef nome, sql
End Sub

Private Sub CreaQuery()
    Dim fraz As String, dal As String, al As String
    ' --- elenchi per caselle combinate ---
    Q "P05_MAST_TB01_QrySlc_01_CONDOMINI", "SELECT ID_COND, COD_COND, DENOMINAZIONE FROM P05_MAST_TB01_CONDOMINI ORDER BY COD_COND"
    Q "P05_MAST_TB02_QrySlc_01_ESERCIZI_COND", "SELECT ID_ESER, ANNO, STATO, DESCRIZIONE FROM P05_MAST_TB02_ESERCIZI WHERE ID_COND=fCond() ORDER BY ANNO DESC"
    Q "P05_MAST_TB06_QrySlc_01_TABELLE_COND", "SELECT ID_TAB, COD_TAB, DESCRIZIONE FROM P05_MAST_TB06_TABELLE_MILL WHERE ID_COND=fCond() ORDER BY NRO_ORD, COD_TAB"
    Q "P05_MAST_TB08_QrySlc_01_CONTI_ESER", "SELECT ID_CONTO, COD_CONTO, DESCRIZIONE, TIPO_CONTO FROM P05_MAST_TB08_PIANO_CONTI WHERE ID_ESER=fEser() ORDER BY NRO_ORD, COD_CONTO"
    Q "P05_MAST_TB08_QrySlc_02_CONTI_SPESA", "SELECT ID_CONTO, COD_CONTO, DESCRIZIONE FROM P05_MAST_TB08_PIANO_CONTI WHERE ID_ESER=fEser() AND TIPO_CONTO='U' ORDER BY NRO_ORD, COD_CONTO"
    Q "P05_MAST_TB03_QrySlc_01_SOGGETTI", "SELECT ID_SOGG, DENOMINAZIONE, COD_SOGG FROM P05_MAST_TB03_SOGGETTI ORDER BY DENOMINAZIONE"
    Q "P05_MAST_TB03_QrySlc_02_SOGG_COND", "SELECT ID_SOGG, DENOMINAZIONE, COD_SOGG FROM P05_MAST_TB03_SOGGETTI WHERE ID_SOGG IN " & _
      "(SELECT t.ID_SOGG FROM P05_MAST_TB05_TITOLARITA AS t INNER JOIN P05_MAST_TB04_UNITA AS u ON t.ID_UNITA=u.ID_UNITA WHERE u.ID_COND=fCond()) ORDER BY DENOMINAZIONE"
    Q "P05_MAST_TB04_QrySlc_02_UNITA_COND", "SELECT ID_UNITA, COD_UNITA, TORRE_SCALA, INTERNO, TIPO_UNITA FROM P05_MAST_TB04_UNITA WHERE ID_COND=fCond() ORDER BY SUB_NUM, COD_UNITA"
    Q "P05_MAST_TB04_QrySlc_01_UNITA_ALL", "SELECT u.ID_UNITA, c.COD_COND & ' - ' & u.COD_UNITA AS UNITA, u.TORRE_SCALA, u.INTERNO, u.TIPO_UNITA " & _
      "FROM P05_MAST_TB04_UNITA AS u INNER JOIN P05_MAST_TB01_CONDOMINI AS c ON u.ID_COND=c.ID_COND ORDER BY c.COD_COND, u.SUB_NUM, u.COD_UNITA"

    ' --- anagrafica ---
    Q "P05_MAST_TB04_QrySlc_03_UNITA_COND", "SELECT * FROM P05_MAST_TB04_UNITA WHERE ID_COND=fCond() ORDER BY SUB_NUM, COD_UNITA"
    Q "P05_MAST_TB06_QrySlc_02_TAB_COND", "SELECT * FROM P05_MAST_TB06_TABELLE_MILL WHERE ID_COND=fCond() ORDER BY NRO_ORD, COD_TAB"
    Q "P05_MAST_TB05_QrySlc_01_TIT_ALL", "SELECT t.*, c.COD_COND, u.COD_UNITA FROM (P05_MAST_TB05_TITOLARITA AS t INNER JOIN P05_MAST_TB04_UNITA AS u ON t.ID_UNITA=u.ID_UNITA) " & _
      "INNER JOIN P05_MAST_TB01_CONDOMINI AS c ON u.ID_COND=c.ID_COND ORDER BY c.COD_COND, u.SUB_NUM, u.COD_UNITA"

    ' --- titolarita nel periodo dell'esercizio (frazione di possesso pro-rata temporis x quota) ---
    dal = "IIf(t.DATA_INGRESSO Is Null Or t.DATA_INGRESSO<e.DATA_INIZIO, e.DATA_INIZIO, t.DATA_INGRESSO)"
    al = "IIf(t.DATA_USCITA Is Null Or t.DATA_USCITA>e.DATA_FINE, e.DATA_FINE, t.DATA_USCITA)"
    fraz = "(" & al & "-" & dal & "+1)/(e.DATA_FINE-e.DATA_INIZIO+1)*Nz(t.QUOTA_PERC,100)/100"
    Q "P05_MAST_TB05_QrySlc_02_PROPR_PERIODO", "SELECT t.ID_TIT, t.ID_UNITA, t.ID_SOGG, t.RUOLO, t.QUOTA_PERC, " & dal & " AS DAL, " & al & " AS AL, " & fraz & " AS FRAZ " & _
      "FROM (P05_MAST_TB05_TITOLARITA AS t INNER JOIN P05_MAST_TB04_UNITA AS u ON t.ID_UNITA=u.ID_UNITA) INNER JOIN P05_MAST_TB02_ESERCIZI AS e ON u.ID_COND=e.ID_COND " & _
      "WHERE e.ID_ESER=fEser() AND t.RUOLO<>'CONDUTTORE' AND (t.DATA_INGRESSO Is Null Or t.DATA_INGRESSO<=e.DATA_FINE) " & _
      "AND (t.DATA_USCITA Is Null Or t.DATA_USCITA>=e.DATA_INIZIO)"
    Q "P05_MAST_TB05_QrySlc_03_TIT_ATTIVE", "SELECT t.*, u.ID_COND FROM P05_MAST_TB05_TITOLARITA AS t INNER JOIN P05_MAST_TB04_UNITA AS u ON t.ID_UNITA=u.ID_UNITA " & _
      "WHERE u.ID_COND=fCond() AND t.RUOLO<>'CONDUTTORE' AND (t.DATA_INGRESSO Is Null Or t.DATA_INGRESSO<=fDataRif()) " & _
      "AND (t.DATA_USCITA Is Null Or t.DATA_USCITA>=fDataRif())"

    ' --- millesimi per proprietario ---
    Q "P05_MAST_TB05_QrySlc_04_MILL_SOGG_DETT", "SELECT a.ID_SOGG, s.DENOMINAZIONE, s.COD_SOGG, u.ID_UNITA, u.COD_UNITA, u.SUB_NUM, u.TORRE_SCALA, u.INTERNO, u.TIPO_UNITA, " & _
      "tb.ID_TAB, tb.COD_TAB, tb.NRO_ORD, tb.DESCRIZIONE AS TABELLA, tb.TIPO_TAB, m.MILLESIMI, a.QUOTA_PERC, m.MILLESIMI*Nz(a.QUOTA_PERC,100)/100 AS MILL_QUOTA " & _
      "FROM (((P05_MAST_TB05_QrySlc_03_TIT_ATTIVE AS a INNER JOIN P05_MAST_TB03_SOGGETTI AS s ON a.ID_SOGG=s.ID_SOGG) INNER JOIN P05_MAST_TB04_UNITA AS u ON a.ID_UNITA=u.ID_UNITA) " & _
      "INNER JOIN P05_MAST_TB07_MILLESIMI AS m ON u.ID_UNITA=m.ID_UNITA) INNER JOIN P05_MAST_TB06_TABELLE_MILL AS tb ON m.ID_TAB=tb.ID_TAB"
    Q "P05_MAST_TB05_QrySlc_05_MILL_SOGG_TAB", "SELECT d.ID_SOGG, d.DENOMINAZIONE, d.ID_TAB, d.NRO_ORD, d.COD_TAB, d.TABELLA, d.TIPO_TAB, Count(d.ID_UNITA) AS NR_UNITA, " & _
      "Sum(d.MILL_QUOTA) AS MILLESIMI FROM P05_MAST_TB05_QrySlc_04_MILL_SOGG_DETT AS d GROUP BY d.ID_SOGG, d.DENOMINAZIONE, d.ID_TAB, d.NRO_ORD, d.COD_TAB, d.TABELLA, d.TIPO_TAB"
    Q "P05_MAST_TB05_QrySlc_06_MILL_XTAB", "TRANSFORM Round(Sum(MILL_QUOTA),4) AS MILL " & _
      "SELECT DENOMINAZIONE AS PROPRIETARIO, Count(ID_UNITA) AS NR_RIGHE, Round(Sum(IIf(TIPO_TAB='GENERALE',MILL_QUOTA,0)),4) AS TOT_GENERALE " & _
      "FROM P05_MAST_TB05_QrySlc_04_MILL_SOGG_DETT GROUP BY DENOMINAZIONE ORDER BY DENOMINAZIONE PIVOT COD_TAB"
    Q "P05_MAST_TB04_QrySlc_04_MILL_UNITA_XTAB", "TRANSFORM Round(Sum(m.MILLESIMI),4) AS MILL " & _
      "SELECT u.SUB_NUM AS N, u.COD_UNITA AS UNITA, u.TORRE_SCALA AS TORRE, u.INTERNO, u.TIPO_UNITA AS TIPO, fTitolari(u.ID_UNITA) AS PROPRIETARI " & _
      "FROM (P05_MAST_TB04_UNITA AS u INNER JOIN P05_MAST_TB07_MILLESIMI AS m ON u.ID_UNITA=m.ID_UNITA) INNER JOIN P05_MAST_TB06_TABELLE_MILL AS tb ON m.ID_TAB=tb.ID_TAB " & _
      "WHERE u.ID_COND=fCond() GROUP BY u.SUB_NUM, u.COD_UNITA, u.TORRE_SCALA, u.INTERNO, u.TIPO_UNITA, fTitolari(u.ID_UNITA) ORDER BY u.SUB_NUM, u.COD_UNITA PIVOT tb.COD_TAB"

    ' --- quadrature ---
    Q "P05_MAST_TB06_QrySlc_03_QUADRATURA_TAB", "SELECT tb.ID_TAB, tb.NRO_ORD, tb.COD_TAB, tb.DESCRIZIONE, tb.TIPO_TAB, tb.TOT_TEORICO, Count(m.ID_MILL) AS NR_UNITA, " & _
      "Round(Nz(Sum(m.MILLESIMI),0),4) AS TOT_MILLESIMI, Round(Nz(Sum(m.MILLESIMI),0)-Nz(tb.TOT_TEORICO,1000),4) AS DIFFERENZA, " & _
      "IIf(Count(m.ID_MILL)=0,'VUOTA',IIf(Abs(Nz(Sum(m.MILLESIMI),0)-Nz(tb.TOT_TEORICO,1000))<0.01,'OK','DA VERIFICARE')) AS ESITO " & _
      "FROM P05_MAST_TB06_TABELLE_MILL AS tb LEFT JOIN P05_MAST_TB07_MILLESIMI AS m ON tb.ID_TAB=m.ID_TAB WHERE tb.ID_COND=fCond() " & _
      "GROUP BY tb.ID_TAB, tb.NRO_ORD, tb.COD_TAB, tb.DESCRIZIONE, tb.TIPO_TAB, tb.TOT_TEORICO ORDER BY tb.NRO_ORD"
    Q "P05_MAST_TB07_QrySlc_02_UNITA_SENZA_PROPR", "SELECT u.ID_UNITA, u.COD_UNITA, u.TORRE_SCALA, u.INTERNO, u.TIPO_UNITA, u.ANNOTAZIONI, " & _
      "(SELECT Sum(m.MILLESIMI) FROM P05_MAST_TB07_MILLESIMI AS m WHERE m.ID_UNITA=u.ID_UNITA) AS MILL_TOTALI FROM P05_MAST_TB04_UNITA AS u " & _
      "WHERE u.ID_COND=fCond() AND u.ID_UNITA NOT IN (SELECT ID_UNITA FROM P05_MAST_TB05_QrySlc_02_PROPR_PERIODO)"
    Q "P05_MAST_TB07_QrySlc_01_MILL_TAB", "SELECT m.ID_MILL, m.ID_TAB, m.ID_UNITA, m.MILLESIMI, u.SUB_NUM, u.TORRE_SCALA, u.INTERNO, u.TIPO_UNITA, fTitolari(m.ID_UNITA) AS PROPRIETARI " & _
      "FROM P05_MAST_TB07_MILLESIMI AS m LEFT JOIN P05_MAST_TB04_UNITA AS u ON m.ID_UNITA=u.ID_UNITA ORDER BY u.SUB_NUM, u.COD_UNITA"

    ' --- preventivo ---
    Q "P05_MAST_TB09_QrySlc_01_PREVENTIVO", "SELECT p.ID_PREV, p.ID_CONTO, p.NRO_RIGA, p.DESCRIZIONE, p.IMPORTO, p.ANNOTAZIONI, c.ID_ESER, c.COD_CONTO, c.NRO_ORD, c.GRUPPO, " & _
      "c.TIPO_CONTO, c.ID_TAB, c.DESCRIZIONE AS CONTO FROM P05_MAST_TB09_PREVENTIVO AS p INNER JOIN P05_MAST_TB08_PIANO_CONTI AS c ON p.ID_CONTO=c.ID_CONTO " & _
      "WHERE c.ID_ESER=fEser() ORDER BY c.NRO_ORD, p.NRO_RIGA"
    Q "P05_MAST_TB09_QrySlc_02_PREV_STAMPA", "SELECT q.*, tb.COD_TAB, tb.DESCRIZIONE AS TABELLA FROM P05_MAST_TB09_QrySlc_01_PREVENTIVO AS q LEFT JOIN P05_MAST_TB06_TABELLE_MILL AS tb ON q.ID_TAB=tb.ID_TAB"
    Q "P05_MAST_TB09_QrySlc_03_PREV_TOT_TAB", "SELECT tb.NRO_ORD, Nz(tb.COD_TAB,'---') AS COD_TABELLA, Nz(tb.DESCRIZIONE,'NON RIPARTITA: assegnare una tabella al conto') AS TABELLA, " & _
      "Sum(q.IMPORTO) AS TOTALE FROM P05_MAST_TB09_QrySlc_01_PREVENTIVO AS q LEFT JOIN P05_MAST_TB06_TABELLE_MILL AS tb ON q.ID_TAB=tb.ID_TAB " & _
      "GROUP BY tb.NRO_ORD, tb.COD_TAB, tb.DESCRIZIONE ORDER BY tb.NRO_ORD"

    ' --- piano dei conti e mastro ---
    Q "P05_MAST_TB08_QrySlc_03_PIANO", "SELECT * FROM P05_MAST_TB08_PIANO_CONTI WHERE ID_ESER=fEser() ORDER BY NRO_ORD, COD_CONTO"
    Q "P05_MAST_TB10_QrySlc_01_MASTRO", "SELECT * FROM P05_MAST_TB10_MASTRO WHERE ID_ESER=fEser() ORDER BY DATA_MOV, NRO_REG"
    Q "P05_MAST_TB10_QrySlc_02_MASTRO_STAMPA", "SELECT m.*, c.COD_CONTO, c.DESCRIZIONE AS CONTO, c.TIPO_CONTO, c.GRUPPO, c.NRO_ORD, s.DENOMINAZIONE AS CONDOMINO " & _
      "FROM (P05_MAST_TB10_MASTRO AS m INNER JOIN P05_MAST_TB08_PIANO_CONTI AS c ON m.ID_CONTO=c.ID_CONTO) LEFT JOIN P05_MAST_TB03_SOGGETTI AS s ON m.ID_SOGG=s.ID_SOGG " & _
      "WHERE m.ID_ESER=fEser()"

    ' --- consuntivo: preventivo vs mastro per conto ---
    Q "P05_MAST_TB09_QrySlc_04_PREV_CONTO", "SELECT p.ID_CONTO, Sum(p.IMPORTO) AS TOT_PREV FROM P05_MAST_TB09_PREVENTIVO AS p INNER JOIN P05_MAST_TB08_PIANO_CONTI AS c " & _
      "ON p.ID_CONTO=c.ID_CONTO WHERE c.ID_ESER=fEser() GROUP BY p.ID_CONTO"
    Q "P05_MAST_TB10_QrySlc_03_MASTRO_CONTO", "SELECT m.ID_CONTO, Sum(m.ENTRATA) AS TOT_ENT, Sum(m.USCITA) AS TOT_USC FROM P05_MAST_TB10_MASTRO AS m " & _
      "WHERE m.ID_ESER=fEser() GROUP BY m.ID_CONTO"
    Q "P05_MAST_TB08_QrySlc_04_CONSUNTIVO_CONTI", "SELECT c.ID_CONTO, c.NRO_ORD, c.COD_CONTO, c.DESCRIZIONE, c.TIPO_CONTO, c.GRUPPO, c.ID_TAB, tb.COD_TAB, " & _
      "CCur(Nz(p.TOT_PREV,0)) AS PREVENTIVO, CCur(Nz(m.TOT_ENT,0)) AS ENTRATE, CCur(Nz(m.TOT_USC,0)) AS USCITE, " & _
      "CCur(IIf(c.TIPO_CONTO='U',Nz(m.TOT_USC,0)-Nz(m.TOT_ENT,0),Nz(m.TOT_ENT,0)-Nz(m.TOT_USC,0))) AS CONSUNTIVO, " & _
      "CCur(IIf(c.TIPO_CONTO='U',Nz(m.TOT_USC,0)-Nz(m.TOT_ENT,0),Nz(m.TOT_ENT,0)-Nz(m.TOT_USC,0))-Nz(p.TOT_PREV,0)) AS SCOSTAMENTO " & _
      "FROM ((P05_MAST_TB08_PIANO_CONTI AS c LEFT JOIN P05_MAST_TB06_TABELLE_MILL AS tb ON c.ID_TAB=tb.ID_TAB) " & _
      "LEFT JOIN P05_MAST_TB09_QrySlc_04_PREV_CONTO AS p ON c.ID_CONTO=p.ID_CONTO) LEFT JOIN P05_MAST_TB10_QrySlc_03_MASTRO_CONTO AS m ON c.ID_CONTO=m.ID_CONTO " & _
      "WHERE c.ID_ESER=fEser() ORDER BY c.NRO_ORD, c.COD_CONTO"

    ' --- riparti ---
    Q "P05_MAST_TB12_QrySlc_01_RIPARTO_DETT", "SELECT r.*, s.DENOMINAZIONE, s.COD_SOGG, u.COD_UNITA, u.SUB_NUM, u.TORRE_SCALA, u.INTERNO, c.COD_CONTO, c.DESCRIZIONE AS CONTO, " & _
      "c.GRUPPO, c.NRO_ORD, tb.COD_TAB, tb.DESCRIZIONE AS TABELLA FROM (((P05_MAST_TB12_RIPARTO AS r LEFT JOIN P05_MAST_TB03_SOGGETTI AS s ON r.ID_SOGG=s.ID_SOGG) " & _
      "LEFT JOIN P05_MAST_TB04_UNITA AS u ON r.ID_UNITA=u.ID_UNITA) LEFT JOIN P05_MAST_TB08_PIANO_CONTI AS c ON r.ID_CONTO=c.ID_CONTO) " & _
      "LEFT JOIN P05_MAST_TB06_TABELLE_MILL AS tb ON r.ID_TAB=tb.ID_TAB WHERE r.ID_ESER=fEser()"
    Q "P05_MAST_TB12_QrySlc_04_RIP_SEL", "SELECT * FROM P05_MAST_TB12_QrySlc_01_RIPARTO_DETT WHERE TIPO_RIP=fTipoRip()"
    Q "P05_MAST_TB12_QrySlc_06_RIP_XTAB", "TRANSFORM Sum(QUOTA) AS Q SELECT DENOMINAZIONE AS CONDOMINO, Sum(QUOTA) AS TOTALE FROM P05_MAST_TB12_QrySlc_04_RIP_SEL " & _
      "GROUP BY DENOMINAZIONE ORDER BY DENOMINAZIONE PIVOT COD_TAB"
    Q "P05_MAST_TB12_QrySlc_03_RIP_QUADRATURA", "SELECT NRO_ORD, COD_CONTO, CONTO, COD_TAB, First(IMPORTO_CONTO) AS DA_RIPARTIRE, Sum(QUOTA) AS RIPARTITO, " & _
      "First(IMPORTO_CONTO)-Sum(QUOTA) AS DIFFERENZA FROM P05_MAST_TB12_QrySlc_04_RIP_SEL GROUP BY NRO_ORD, COD_CONTO, CONTO, COD_TAB ORDER BY NRO_ORD"
    Q "P05_MAST_TB12_QrySlc_02_RIP_ELENCO", "SELECT DENOMINAZIONE, COD_UNITA, TORRE_SCALA, INTERNO, COD_CONTO, CONTO, COD_TAB, MILLESIMI, FRAZ_POSSESSO, IMPORTO_CONTO, QUOTA " & _
      "FROM P05_MAST_TB12_QrySlc_04_RIP_SEL ORDER BY DENOMINAZIONE, SUB_NUM, NRO_ORD"
    Q "P05_MAST_TB12_QrySlc_05_RIP_SOGG_CONTO", "SELECT d.TIPO_RIP, d.ID_SOGG, d.DENOMINAZIONE, d.NRO_ORD, d.COD_CONTO, d.CONTO, d.GRUPPO, d.COD_TAB, d.TABELLA, " & _
      "First(d.IMPORTO_CONTO) AS IMP_CONTO, Sum(d.MILLESIMI*d.FRAZ_POSSESSO) AS MILL_EFFETTIVI, Sum(d.QUOTA) AS QUOTA FROM P05_MAST_TB12_QrySlc_01_RIPARTO_DETT AS d " & _
      "GROUP BY d.TIPO_RIP, d.ID_SOGG, d.DENOMINAZIONE, d.NRO_ORD, d.COD_CONTO, d.CONTO, d.GRUPPO, d.COD_TAB, d.TABELLA"

    ' --- versamenti e situazione condomini ---
    Q "P05_MAST_TB10_QrySlc_04_VERSAMENTI", "SELECT m.ID_MOV, m.ID_SOGG, m.DATA_MOV, m.NRO_REG, c.COD_CONTO, c.DESCRIZIONE AS CONTO, m.DESCRIZIONE, m.ENTRATA, m.USCITA, " & _
      "Nz(m.ENTRATA,0)-Nz(m.USCITA,0) AS NETTO FROM P05_MAST_TB10_MASTRO AS m INNER JOIN P05_MAST_TB08_PIANO_CONTI AS c ON m.ID_CONTO=c.ID_CONTO " & _
      "WHERE m.ID_ESER=fEser() AND c.TIPO_CONTO='E' AND m.ID_SOGG Is Not Null"
    Q "P05_MAST_TB11_QrySlc_02_SIT_UNION", "SELECT ID_SOGG, CCur(SALDO) AS S_INI, CCur(0) AS Q_PREV, CCur(0) AS Q_CONS, CCur(0) AS VERS FROM P05_MAST_TB11_SALDI_INIZIALI WHERE ID_ESER=fEser() " & _
      "UNION ALL SELECT ID_SOGG, CCur(0), CCur(QUOTA), CCur(0), CCur(0) FROM P05_MAST_TB12_RIPARTO WHERE ID_ESER=fEser() AND TIPO_RIP='P' " & _
      "UNION ALL SELECT ID_SOGG, CCur(0), CCur(0), CCur(QUOTA), CCur(0) FROM P05_MAST_TB12_RIPARTO WHERE ID_ESER=fEser() AND TIPO_RIP='C' " & _
      "UNION ALL SELECT ID_SOGG, CCur(0), CCur(0), CCur(0), CCur(NETTO) FROM P05_MAST_TB10_QrySlc_04_VERSAMENTI"
    Q "P05_MAST_TB11_QrySlc_01_SITUAZIONE", "SELECT x.ID_SOGG, s.DENOMINAZIONE, s.COD_SOGG, Sum(x.S_INI) AS SALDO_INIZIALE, Sum(x.Q_PREV) AS QUOTA_PREVENTIVO, " & _
      "CCur(Round((Sum(x.S_INI)+Sum(x.Q_PREV))/IIf(Nz(e.NRO_RATE,0)=0,1,e.NRO_RATE),2)) AS RATA, Sum(x.Q_CONS) AS QUOTA_CONSUNTIVO, Sum(x.VERS) AS VERSATO, " & _
      "Sum(x.S_INI)+Sum(x.Q_PREV)-Sum(x.VERS) AS SALDO_PREVENTIVO, Sum(x.S_INI)+Sum(x.Q_CONS)-Sum(x.VERS) AS SALDO_CONSUNTIVO " & _
      "FROM (P05_MAST_TB11_QrySlc_02_SIT_UNION AS x INNER JOIN P05_MAST_TB03_SOGGETTI AS s ON x.ID_SOGG=s.ID_SOGG), P05_MAST_TB02_ESERCIZI AS e " & _
      "WHERE e.ID_ESER=fEser() GROUP BY x.ID_SOGG, s.DENOMINAZIONE, s.COD_SOGG, e.NRO_RATE ORDER BY s.DENOMINAZIONE"

    ' --- scheda proprietario (soggetto corrente fSogg) ---
    Q "P05_MAST_TB03_QrySlc_03_SOGG_COND", "SELECT * FROM P05_MAST_TB03_SOGGETTI WHERE ID_SOGG IN (SELECT t.ID_SOGG FROM P05_MAST_TB05_TITOLARITA AS t " & _
      "INNER JOIN P05_MAST_TB04_UNITA AS u ON t.ID_UNITA=u.ID_UNITA WHERE u.ID_COND=fCond()) ORDER BY DENOMINAZIONE"
    Q "P05_MAST_TB05_QrySlc_09_TIT_SOGG", "SELECT t.*, u.COD_UNITA, u.TORRE_SCALA, u.INTERNO, u.TIPO_UNITA FROM P05_MAST_TB05_TITOLARITA AS t INNER JOIN P05_MAST_TB04_UNITA AS u " & _
      "ON t.ID_UNITA=u.ID_UNITA WHERE u.ID_COND=fCond() AND t.ID_SOGG=fSogg() ORDER BY u.SUB_NUM, u.COD_UNITA"
    Q "P05_MAST_TB05_QrySlc_08_MILL_XTAB_UNITA", "TRANSFORM Round(Sum(MILL_QUOTA),4) AS MILL SELECT SUB_NUM AS N, COD_UNITA AS UNITA, TORRE_SCALA AS TORRE, INTERNO, " & _
      "TIPO_UNITA AS TIPO, QUOTA_PERC AS QUOTA FROM P05_MAST_TB05_QrySlc_04_MILL_SOGG_DETT WHERE ID_SOGG=fSogg() " & _
      "GROUP BY SUB_NUM, COD_UNITA, TORRE_SCALA, INTERNO, TIPO_UNITA, QUOTA_PERC ORDER BY SUB_NUM, COD_UNITA PIVOT COD_TAB"
    Q "P05_MAST_TB05_QrySlc_07_MILL_XTAB_TOT", "TRANSFORM Round(Sum(MILL_QUOTA),4) AS MILL SELECT 'TOTALE PROPRIETARIO' AS RIEPILOGO, " & _
      "Round(Sum(IIf(TIPO_TAB='GENERALE',MILL_QUOTA,0)),4) AS TOT_GENERALE FROM P05_MAST_TB05_QrySlc_04_MILL_SOGG_DETT WHERE ID_SOGG=fSogg() " & _
      "GROUP BY 'TOTALE PROPRIETARIO' PIVOT COD_TAB"
    Q "P05_MAST_TB12_QrySlc_08_RIP_P_SOGG", "SELECT * FROM P05_MAST_TB12_QrySlc_05_RIP_SOGG_CONTO WHERE TIPO_RIP='P' AND ID_SOGG=fSogg() ORDER BY NRO_ORD, COD_CONTO"
    Q "P05_MAST_TB12_QrySlc_07_RIP_C_SOGG", "SELECT * FROM P05_MAST_TB12_QrySlc_05_RIP_SOGG_CONTO WHERE TIPO_RIP='C' AND ID_SOGG=fSogg() ORDER BY NRO_ORD, COD_CONTO"
    Q "P05_MAST_TB10_QrySlc_05_VERS_SOGG", "SELECT * FROM P05_MAST_TB10_QrySlc_04_VERSAMENTI WHERE ID_SOGG=fSogg() ORDER BY DATA_MOV, NRO_REG"
    Q "P05_MAST_TB11_QrySlc_03_SIT_SOGG", "SELECT * FROM P05_MAST_TB11_QrySlc_01_SITUAZIONE WHERE ID_SOGG=fSogg()"

    ' --- sorgenti delle stampe ---
    Q "P05_MAST_TB03_QrySlc_04_ANAGRAFICA_STAMPA", "SELECT s.ID_SOGG, s.DENOMINAZIONE, s.COD_SOGG, s.COD_FISCALE, s.PARTITA_IVA, s.INDIRIZZO, s.COMUNE, s.CAP, s.TELEFONO, s.CELLULARE, " & _
      "s.EMAIL, s.PEC, t.RUOLO, t.QUOTA_PERC, t.DATA_INGRESSO, t.DATA_USCITA, u.COD_UNITA, u.SUB_NUM, u.TORRE_SCALA, u.INTERNO, u.TIPO_UNITA, " & _
      "IIf(t.DATA_USCITA Is Null Or t.DATA_USCITA>=Date(),'ATTIVO','CESSATO') AS STATO_TIT " & _
      "FROM (P05_MAST_TB03_SOGGETTI AS s INNER JOIN P05_MAST_TB05_TITOLARITA AS t ON s.ID_SOGG=t.ID_SOGG) INNER JOIN P05_MAST_TB04_UNITA AS u ON t.ID_UNITA=u.ID_UNITA " & _
      "WHERE u.ID_COND=fCond()"
    Q "P05_MAST_TB06_QrySlc_04_TABELLE_STAMPA", "SELECT tb.ID_TAB, tb.NRO_ORD, tb.COD_TAB, tb.DESCRIZIONE AS TABELLA, tb.TIPO_TAB, tb.TOT_TEORICO, u.COD_UNITA, u.SUB_NUM, u.TORRE_SCALA, " & _
      "u.INTERNO, u.TIPO_UNITA, fTitolari(u.ID_UNITA) AS PROPRIETARI, m.MILLESIMI FROM (P05_MAST_TB06_TABELLE_MILL AS tb INNER JOIN P05_MAST_TB07_MILLESIMI AS m " & _
      "ON tb.ID_TAB=m.ID_TAB) INNER JOIN P05_MAST_TB04_UNITA AS u ON m.ID_UNITA=u.ID_UNITA WHERE tb.ID_COND=fCond()"
    Q "P05_MAST_TB12_QrySlc_09_RIP_P_STAMPA", "SELECT q.*, z.SALDO_INIZIALE, z.QUOTA_PREVENTIVO, z.RATA, z.VERSATO, z.SALDO_PREVENTIVO FROM P05_MAST_TB12_QrySlc_05_RIP_SOGG_CONTO AS q " & _
      "LEFT JOIN P05_MAST_TB11_QrySlc_01_SITUAZIONE AS z ON q.ID_SOGG=z.ID_SOGG WHERE q.TIPO_RIP='P'"
    Q "P05_MAST_TB12_QrySlc_10_RIP_C_STAMPA", "SELECT q.*, z.SALDO_INIZIALE, z.QUOTA_CONSUNTIVO, z.VERSATO, z.SALDO_CONSUNTIVO FROM P05_MAST_TB12_QrySlc_05_RIP_SOGG_CONTO AS q " & _
      "LEFT JOIN P05_MAST_TB11_QrySlc_01_SITUAZIONE AS z ON q.ID_SOGG=z.ID_SOGG WHERE q.TIPO_RIP='C'"
    L "Query create"
End Sub

' =====================================================================
'  STRUMENTI PER MASCHERE
' =====================================================================
Private Function NuovaForm(ByVal src As String, ByVal titolo As String, ByVal vista As Integer, _
                           Optional ByVal larghezza As Double = 18, Optional ByVal conTestata As Boolean = True) As Form
    Dim f As Form
    Set f = CreateForm()
    f.RecordSource = src
    f.Caption = titolo
    f.DefaultView = vista
    f.Width = cm(larghezza)
    f.AutoCenter = True
    f.ScrollBars = IIf(vista = 0, 0, 2)
    f.RecordSelectors = (vista <> 0)
    f.NavigationButtons = (vista <> 0)
    f.DividingLines = False
    f.Section(acDetail).BackColor = C_BIANCO
    If vista = 2 Then
        f.AllowFormView = False
    Else
        f.AllowDatasheetView = False
    End If
    If conTestata And vista <> 2 Then
        L "    hdr/ftr"
        DoCmd.RunCommand acCmdFormHdrFtr
        L "    hdr/ftr ok"
        f.Section(acHeader).BackColor = C_BLU
        f.Section(acFooter).BackColor = C_GRIGIO
        f.Section(acHeader).Height = cm(1.2)
        f.Section(acFooter).Height = cm(0.1)
    End If
    Set NuovaForm = f
End Function

Private Sub SalvaForm(f As Form, ByVal nome As String)
    Dim tmp As String
    tmp = f.Name
    DoCmd.Close acForm, tmp, acSaveYes
    On Error Resume Next
    DoCmd.DeleteObject acForm, nome
    On Error GoTo 0
    DoCmd.Rename nome, acForm, tmp
    L "  maschera " & nome
End Sub

Private Function Etich(f As Object, ByVal sez As Integer, ByVal testo As String, ByVal x As Double, ByVal y As Double, _
                       ByVal w As Double, Optional ByVal h As Double = 0.5, Optional ByVal grassetto As Boolean = False, _
                       Optional ByVal colore As Long = -1, Optional ByVal padre As String = "", Optional ByVal dim_ As Integer = 9) As Control
    Dim c As Control
    If TypeOf f Is Form Then
        Set c = CreateControl(f.Name, acLabel, sez, padre, "", cm(x), cm(y), cm(w), cm(h))
    Else
        Set c = CreateReportControl(f.Name, acLabel, sez, padre, "", cm(x), cm(y), cm(w), cm(h))
    End If
    c.Caption = testo
    c.FontBold = grassetto
    c.FontSize = dim_
    If colore <> -1 Then c.ForeColor = colore
    Set Etich = c
End Function

Private Function Testo(f As Object, ByVal sez As Integer, ByVal origine As String, ByVal x As Double, ByVal y As Double, _
                       ByVal w As Double, Optional ByVal h As Double = 0.5, Optional ByVal fmt As String = "", _
                       Optional ByVal bloccato As Boolean = False, Optional ByVal padre As String = "") As Control
    Dim c As Control
    If TypeOf f Is Form Then
        Set c = CreateControl(f.Name, acTextBox, sez, padre, "", cm(x), cm(y), cm(w), cm(h))
    Else
        Set c = CreateReportControl(f.Name, acTextBox, sez, padre, "", cm(x), cm(y), cm(w), cm(h))
    End If
    c.ControlSource = origine
    If Left(origine, 1) <> "=" Then c.Name = origine
    If fmt <> "" Then
        c.Format = fmt
        If fmt <> "Short Date" Then c.TextAlign = 3
    End If
    c.FontSize = 9
    If bloccato And TypeOf f Is Form Then
        c.Locked = True
        c.BackColor = C_GRIGIO
        c.TabStop = False
    End If
    If TypeOf f Is Report Then c.BorderStyle = 0
    Set Testo = c
End Function

Private Function Combo(f As Form, ByVal sez As Integer, ByVal campo As String, ByVal rowSrc As String, ByVal nCol As Integer, _
                       ByVal larghezze As String, ByVal x As Double, ByVal y As Double, ByVal w As Double, _
                       Optional ByVal h As Double = 0.5, Optional ByVal listaValori As Boolean = False) As Control
    Dim c As Control
    Set c = CreateControl(f.Name, acComboBox, sez, "", "", cm(x), cm(y), cm(w), cm(h))
    If campo <> "" Then c.ControlSource = campo: c.Name = campo
    c.RowSourceType = IIf(listaValori, "Value List", "Table/Query")
    c.RowSource = rowSrc
    c.ColumnCount = nCol
    c.BoundColumn = 1
    c.ColumnWidths = larghezze
    c.ListWidth = cm(14)
    c.ListRows = 20
    c.LimitToList = True
    c.FontSize = 9
    Set Combo = c
End Function

Private Function Pulsante(f As Form, ByVal sez As Integer, ByVal nome As String, ByVal caption As String, ByVal azione As String, _
                          ByVal x As Double, ByVal y As Double, ByVal w As Double, Optional ByVal h As Double = 0.7) As Control
    Dim c As Control
    Set c = CreateControl(f.Name, acCommandButton, sez, "", "", cm(x), cm(y), cm(w), cm(h))
    c.Name = nome
    c.Caption = caption
    c.OnClick = azione
    c.FontSize = 9
    Set Pulsante = c
End Function

Private Function SottoForm(f As Form, ByVal nome As String, ByVal oggetto As String, ByVal x As Double, ByVal y As Double, _
                           ByVal w As Double, ByVal h As Double, Optional ByVal padre As String = "", _
                           Optional ByVal linkM As String = "", Optional ByVal linkC As String = "") As Control
    Dim c As Control
    Set c = CreateControl(f.Name, acSubform, acDetail, padre, "", cm(x), cm(y), cm(w), cm(h))
    c.Name = nome
    c.SourceObject = oggetto
    If linkM <> "" Then c.LinkMasterFields = linkM: c.LinkChildFields = linkC
    Set SottoForm = c
End Function

Private Sub Titolo(f As Form, ByVal tit As String, Optional ByVal conCorrente As Boolean = True)
    Etich f, acHeader, tit, 0.3, 0.1, 12, 0.6, True, C_BIANCO, , 13
    If conCorrente Then
        Dim c As Control
        Set c = Testo(f, acHeader, "=fDescrCorrente()", 0.3, 0.7, f.Width / 567 - 0.6, 0.45)
        c.BackStyle = 0: c.BorderStyle = 0: c.ForeColor = C_AZZ: c.Locked = True: c.TabStop = False: c.Name = "txtCorrente"
    End If
End Sub

' griglia di colonne per maschere continue / foglio dati e report
' voce: "CAMPO|Etichetta|larghezza cm|tipo|extra"
'   tipo: T testo, L testo bloccato, E euro, M millesimi, N numero, P percentuale, D data,
'         C combo (extra = origine#ncol#larghezze), V elenco valori (extra = valori), K casella di controllo
Private Sub Griglia(f As Object, ByVal voci As Variant, Optional ByVal x0 As Double = 0.1, _
                    Optional ByVal sezEtich As Integer = acHeader, Optional ByVal yEtich As Double = -1, _
                    Optional ByVal sezDett As Integer = acDetail)
    Dim i As Integer, p() As String, x As Double, w As Double, c As Control, lb As Control
    Dim isDS As Boolean, isRpt As Boolean, ex() As String
    isRpt = (TypeOf f Is Report)
    If Not isRpt Then isDS = (f.DefaultView = 2)
    If yEtich < 0 Then yEtich = IIf(isRpt, 0.1, 1.25)
    x = x0
    For i = LBound(voci) To UBound(voci)
        p = Split(voci(i) & "||||", "|")
        w = CDbl(Replace(p(2), ".", Mid(CStr(1.5), 2, 1)))
        Select Case p(3)
            Case "C"
                ex = Split(p(4), "#")
                Set c = Combo(f, sezDett, p(0), ex(0), CInt(ex(1)), ex(2), x, 0.02, w)
            Case "V"
                Set c = Combo(f, sezDett, p(0), p(4), 1, "", x, 0.02, w, , True)
            Case "K"
                If isRpt Then
                    Set c = CreateReportControl(f.Name, acCheckBox, sezDett, "", p(0), cm(x + w / 2 - 0.2), cm(0.05))
                Else
                    Set c = CreateControl(f.Name, acCheckBox, sezDett, "", p(0), cm(x + w / 2 - 0.2), cm(0.05))
                End If
                c.Name = p(0)
            Case Else
                Set c = Testo(f, sezDett, p(0), x, 0.02, w, 0.5, FormatoTipo(p(3)), (p(3) = "L"))
        End Select
        If isDS Then
            Set lb = CreateControl(f.Name, acLabel, sezDett, c.Name, "", cm(x), 0, cm(w), cm(0.5))
            lb.Caption = p(1)
            c.ColumnWidth = cm(w)
        Else
            Set lb = Etich(f, sezEtich, p(1), x, yEtich, w, 0.45, True, IIf(isRpt, 0, C_BIANCO), , 8)
            If InStr("EMNP", p(3)) > 0 And p(3) <> "" Then lb.TextAlign = 3
        End If
        x = x + w + 0.05
    Next
    If Not isRpt And Not isDS Then
        f.Section(acDetail).Height = cm(0.56)
        If sezEtich = acHeader Then f.Section(acHeader).Height = cm(yEtich + 0.55)
    End If
    If isRpt Then
        f.Section(sezDett).Height = cm(0.55)
        If sezEtich = acPageHeader Then f.Section(acPageHeader).Height = cm(yEtich + 0.6)
    End If
End Sub

Private Function FormatoTipo(ByVal t As String) As String
    Select Case t
        Case "E": FormatoTipo = "#,##0.00;-#,##0.00;0.00"
        Case "M": FormatoTipo = "#,##0.0000"
        Case "P": FormatoTipo = "0.00"
        Case "N": FormatoTipo = "0"
        Case "D": FormatoTipo = "Short Date"
    End Select
End Function

' posizione x (cm) della colonna n nella griglia
Private Function ColX(ByVal voci As Variant, ByVal n As Integer, Optional ByVal x0 As Double = 0.1) As Double
    Dim i As Integer, x As Double, p() As String
    x = x0
    For i = LBound(voci) To n - 1
        p = Split(voci(i) & "||||", "|")
        x = x + CDbl(Replace(p(2), ".", Mid(CStr(1.5), 2, 1))) + 0.05
    Next
    ColX = x
End Function

Private Function ColW(ByVal voci As Variant, ByVal n As Integer) As Double
    Dim p() As String
    p = Split(voci(n) & "||||", "|")
    ColW = CDbl(Replace(p(2), ".", Mid(CStr(1.5), 2, 1)))
End Function

' totale in pie' di maschera/gruppo sotto la colonna n
Private Function Totale(f As Object, ByVal sez As Integer, ByVal voci As Variant, ByVal n As Integer, ByVal campo As String, _
                        Optional ByVal y As Double = 0.1, Optional ByVal etichetta As String = "") As Control
    Dim c As Control, x As Double, w As Double, fmtT As String
    x = ColX(voci, n): w = ColW(voci, n)
    fmtT = FormatoTipo(Split(voci(n) & "||||", "|")(3))
    If fmtT = "" Then fmtT = "#,##0.00"
    Set c = Testo(f, sez, "=Sum([" & campo & "])", x, y, w, 0.5, fmtT, True)
    c.FontBold = True
    If etichetta <> "" Then
        Dim lb As Control
        Set lb = Etich(f, sez, etichetta, IIf(x - 4.05 < 0, 0, x - 4.05), y, 4, 0.5, True)
        lb.TextAlign = 3
    End If
    Set Totale = c
End Function

' campi verticali per maschere singole: "CAMPO|Etichetta|larghezza|tipo|extra"
Private Sub Campi(f As Form, ByVal voci As Variant, ByVal x As Double, ByVal y As Double, Optional ByVal wEt As Double = 3.2)
    Dim i As Integer, p() As String, c As Control, w As Double, ex() As String
    For i = LBound(voci) To UBound(voci)
        p = Split(voci(i) & "||||", "|")
        w = CDbl(Replace(p(2), ".", Mid(CStr(1.5), 2, 1)))
        Select Case p(3)
            Case "C"
                ex = Split(p(4), "#")
                Set c = Combo(f, acDetail, p(0), ex(0), CInt(ex(1)), ex(2), x + wEt, y, w)
            Case "V"
                Set c = Combo(f, acDetail, p(0), p(4), 1, "", x + wEt, y, w, , True)
            Case "K"
                Set c = CreateControl(f.Name, acCheckBox, acDetail, "", p(0), cm(x + wEt), cm(y + 0.05))
                c.Name = p(0)
            Case "X"
                Set c = Testo(f, acDetail, p(0), x + wEt, y, w, 1.3)
                c.ScrollBars = 2
            Case Else
                Set c = Testo(f, acDetail, p(0), x + wEt, y, w, 0.5, FormatoTipo(p(3)), (p(3) = "L"))
        End Select
        Etich f, acDetail, p(1), x, y, wEt - 0.1, 0.5
        y = y + IIf(p(3) = "X", 1.4, 0.58)
    Next
End Sub

' combo di ricerca record in testata
Private Sub Cerca(f As Form, ByVal origine As String, ByVal campo As String, ByVal x As Double, ByVal larghezze As String, ByVal nCol As Integer)
    Dim c As Control
    Etich f, acHeader, "Cerca:", x, 0.15, 1.2, 0.5, True, C_BIANCO
    Set c = Combo(f, acHeader, "", origine, nCol, larghezze, x + 1.2, 0.12, 5)
    c.Name = "cboCerca"
    c.AfterUpdate = "=CercaRecord(""" & campo & """)"
End Sub

Private Sub Nascosto(f As Form, ByVal campo As String, Optional ByVal predef As String = "")
    Dim c As Control
    Set c = Testo(f, acDetail, campo, 0, 0, 0.3, 0.3)
    c.Visible = False
    If predef <> "" Then c.DefaultValue = predef
End Sub

' =====================================================================
'  MASCHERE
' =====================================================================
Private Sub CreaMaschere()
    Dim f As Form, g As Variant, c As Control, t As Control, i As Integer

    ' ---------------- F01 CONDOMINI ED ESERCIZI ----------------
    Passo "P05_MAST_TB02_Frm_01_SUB_ESERCIZI"
    Set f = NuovaForm("SELECT * FROM P05_MAST_TB02_ESERCIZI ORDER BY ANNO DESC", "Esercizi", 2)
    Griglia f, Array("ANNO|Anno|1.4|N", "DESCRIZIONE|Descrizione|6|T", "DATA_INIZIO|Inizio|2.2|D", "DATA_FINE|Fine|2.2|D", _
        "STATO|Stato|2.4|V|""PREVENTIVO"";""ATTIVO"";""CHIUSO""", "NRO_RATE|Nr.rate|1.4|N", "DATA_APPROV_PREV|Appr.prev.|2.2|D", _
        "DATA_APPROV_CONS|Appr.cons.|2.2|D", "ID_ESER|ID|1|L")
    SalvaForm f, "P05_MAST_TB02_Frm_01_SUB_ESERCIZI"

    Passo "P05_MAST_TB01_Frm_01_CONDOMINI"
    Set f = NuovaForm("SELECT * FROM P05_MAST_TB01_CONDOMINI ORDER BY COD_COND", "Condomini ed esercizi", 0, 24)
    Titolo f, "CONDOMINI ED ESERCIZI", False
    Cerca f, "P05_MAST_TB01_QrySlc_01_CONDOMINI", "ID_COND", 12.5, "0;2000;4500", 3
    Campi f, Array("COD_COND|Codice condominio|3|T", "DENOMINAZIONE|Denominazione|9|T", "INDIRIZZO|Indirizzo|9|T", "CITTA|Citta'|5|T", _
        "CAP|CAP|2|T", "COD_FISCALE|Codice fiscale|4|T"), 0.3, 0.3
    Campi f, Array("BANCA|Banca|6|T", "IBAN|IBAN|6.5|T", "AMMINISTRATORE|Amministratore|6|T", "ATTIVO|Attivo|1|K", "ANNOTAZIONI|Note|6.5|X"), 13, 0.3, 3
    Etich f, acDetail, "Esercizi del condominio (anno di gestione, stato PREVENTIVO -> ATTIVO -> CHIUSO)", 0.3, 4.2, 15, 0.5, True, C_BLU
    SottoForm f, "sfEsercizi", "P05_MAST_TB02_Frm_01_SUB_ESERCIZI", 0.3, 4.8, 23.3, 5.5, , "ID_COND", "ID_COND"
    SalvaForm f, "P05_MAST_TB01_Frm_01_CONDOMINI"

    ' ---------------- F02 ANAGRAFICA SOGGETTI (MASTER) ----------------
    Passo "P05_MAST_TB05_Frm_01_SUB_TITOLARITA"
    Set f = NuovaForm("P05_MAST_TB05_QrySlc_01_TIT_ALL", "Proprieta'", 2)
    Griglia f, Array("COD_COND|Condominio|2.2|L", "ID_UNITA|Unita' (cond. - sub)|3.5|C|P05_MAST_TB04_QrySlc_01_UNITA_ALL#5#0;2500;1000;1200;1500", _
        "RUOLO|Ruolo|3|V|""PROPRIETARIO"";""USUFRUTTUARIO"";""CONDUTTORE""", "QUOTA_PERC|Quota %|1.6|P", _
        "DATA_INGRESSO|Ingresso|2.3|D", "DATA_USCITA|Uscita|2.3|D", "ANNOTAZIONI|Note|7|T")
    SalvaForm f, "P05_MAST_TB05_Frm_01_SUB_TITOLARITA"

    Passo "P05_MAST_TB03_Frm_01_SOGGETTI"
    Set f = NuovaForm("SELECT * FROM P05_MAST_TB03_SOGGETTI ORDER BY DENOMINAZIONE", "Anagrafica soggetti (master proprietari)", 0, 25)
    Titolo f, "ANAGRAFICA MASTER - TUTTI I PROPRIETARI E CONDUTTORI", False
    Cerca f, "P05_MAST_TB03_QrySlc_01_SOGGETTI", "ID_SOGG", 15, "0;5000;2000", 3
    Campi f, Array("COD_SOGG|Codice|3|T", "TIPO_SOGG|Tipo|3|V|""PERSONA"";""SOCIETA""", "DENOMINAZIONE|Denominazione|8.5|T", _
        "COGNOME|Cognome|5|T", "NOME|Nome|5|T", "COD_FISCALE|Codice fiscale|4.5|T", "PARTITA_IVA|Partita IVA|4.5|T", _
        "DATA_NASCITA|Data nascita|2.5|D", "COMUNE_NASCITA|Comune nascita|5|T"), 0.3, 0.3
    Campi f, Array("INDIRIZZO|Indirizzo|7|T", "COMUNE|Comune|5|T", "CAP|CAP|2|T", "PROVINCIA|Prov.|1.2|T", "TELEFONO|Telefono|4|T", _
        "CELLULARE|Cellulare|4|T", "EMAIL|E-mail|7|T", "PEC|PEC|7|T", "ANNOTAZIONI|Note|7|X"), 13, 0.3, 2.6
    Etich f, acDetail, "Proprieta' in tutti i condomini, con data di ingresso e di uscita", 0.3, 6.3, 15, 0.5, True, C_BLU
    SottoForm f, "sfTitolarita", "P05_MAST_TB05_Frm_01_SUB_TITOLARITA", 0.3, 6.9, 24.3, 5, , "ID_SOGG", "ID_SOGG"
    SalvaForm f, "P05_MAST_TB03_Frm_01_SOGGETTI"

    ' ---------------- F03 UNITA IMMOBILIARI ----------------
    Passo "P05_MAST_TB05_Frm_02_SUB_TITOLARI"
    Set f = NuovaForm("SELECT * FROM P05_MAST_TB05_TITOLARITA ORDER BY DATA_INGRESSO", "Titolari", 2)
    Griglia f, Array("ID_SOGG|Soggetto|5.5|C|P05_MAST_TB03_QrySlc_01_SOGGETTI#3#0;5000;1800", "RUOLO|Ruolo|2.8|V|""PROPRIETARIO"";""USUFRUTTUARIO"";""CONDUTTORE""", _
        "QUOTA_PERC|Quota %|1.5|P", "DATA_INGRESSO|Ingresso|2.2|D", "DATA_USCITA|Uscita|2.2|D", "ANNOTAZIONI|Note|4|T")
    SalvaForm f, "P05_MAST_TB05_Frm_02_SUB_TITOLARI"

    Passo "P05_MAST_TB07_Frm_01_SUB_MILLESIMI"
    Set f = NuovaForm("SELECT * FROM P05_MAST_TB07_MILLESIMI", "Millesimi", 2)
    Griglia f, Array("ID_TAB|Tabella|7|C|P05_MAST_TB06_QrySlc_01_TABELLE_COND#3#0;1500;6000", "MILLESIMI|Millesimi|2.5|M")
    SalvaForm f, "P05_MAST_TB07_Frm_01_SUB_MILLESIMI"

    Passo "P05_MAST_TB04_Frm_01_UNITA"
    Set f = NuovaForm("P05_MAST_TB04_QrySlc_03_UNITA_COND", "Unita' immobiliari", 0, 25)
    Titolo f, "UNITA' IMMOBILIARI DEL CONDOMINIO"
    Cerca f, "P05_MAST_TB04_QrySlc_02_UNITA_COND", "ID_UNITA", 15, "0;1500;1000;1200;1800", 5
    Nascosto f, "ID_COND", "=fCond()"
    Campi f, Array("COD_UNITA|Codice / Sub|2.5|T", "SUB_NUM|Ordine (num.)|1.8|N", "TORRE_SCALA|Torre / Scala|2.5|T", "INTERNO|Interno|2.5|T", _
        "PIANO|Piano|2|T", "TIPO_UNITA|Tipo unita'|3.5|T"), 0.3, 0.3
    Campi f, Array("FOGLIO|Foglio|2|T", "PARTICELLA|Particella|2|T", "CATEGORIA_CAT|Categoria cat.|2|T", "ATTIVA|Attiva|1|K", "ANNOTAZIONI|Note|8|X"), 8.5, 0.3, 2.8
    Etich f, acDetail, "Titolari (ingresso / uscita)", 0.3, 4.1, 10, 0.5, True, C_BLU
    SottoForm f, "sfTitolari", "P05_MAST_TB05_Frm_02_SUB_TITOLARI", 0.3, 4.6, 15.5, 5, , "ID_UNITA", "ID_UNITA"
    Etich f, acDetail, "Millesimi per tabella", 16.2, 4.1, 8, 0.5, True, C_BLU
    SottoForm f, "sfMillesimi", "P05_MAST_TB07_Frm_01_SUB_MILLESIMI", 16.2, 4.6, 8.5, 5, , "ID_UNITA", "ID_UNITA"
    SalvaForm f, "P05_MAST_TB04_Frm_01_UNITA"

    ' ---------------- F04 TABELLE MILLESIMALI ----------------
    Passo "P05_MAST_TB07_Frm_02_SUB_MILL"
    g = Array("ID_UNITA|Unita'|2.2|C|P05_MAST_TB04_QrySlc_02_UNITA_COND#5#0;1500;1000;1200;1800", "TORRE_SCALA|Torre|1.3|L", "INTERNO|Interno|1.5|L", _
              "TIPO_UNITA|Tipo|1.6|L", "PROPRIETARI|Proprietari attuali|7.5|L", "MILLESIMI|Millesimi|2.3|M")
    Set f = NuovaForm("P05_MAST_TB07_QrySlc_01_MILL_TAB", "Millesimi della tabella", 1, 17.5)
    Griglia f, g, , , 0.1
    f.Section(acHeader).Height = cm(0.65)
    f.Section(acFooter).Height = cm(0.7)
    Totale f, acFooter, g, 5, "MILLESIMI", 0.1, "Totale tabella:"
    SalvaForm f, "P05_MAST_TB07_Frm_02_SUB_MILL"

    Passo "P05_MAST_TB06_Frm_01_SUB_QUADR"
    Set f = NuovaForm("P05_MAST_TB06_QrySlc_03_QUADRATURA_TAB", "Quadratura", 2)
    Griglia f, Array("COD_TAB|Tabella|1.8|L", "DESCRIZIONE|Descrizione|6|L", "TIPO_TAB|Tipo|2|L", "NR_UNITA|Unita'|1.3|N", _
        "TOT_MILLESIMI|Totale|2.2|M", "TOT_TEORICO|Teorico|1.8|M", "DIFFERENZA|Differenza|2|M", "ESITO|Esito|2.5|L")
    f.AllowEdits = False: f.AllowAdditions = False: f.AllowDeletions = False
    SalvaForm f, "P05_MAST_TB06_Frm_01_SUB_QUADR"

    Passo "P05_MAST_TB06_Frm_02_TABELLE"
    Set f = NuovaForm("P05_MAST_TB06_QrySlc_02_TAB_COND", "Tabelle millesimali", 0, 27)
    Titolo f, "TABELLE MILLESIMALI (generale + speciali) E QUADRATURA"
    Cerca f, "P05_MAST_TB06_QrySlc_01_TABELLE_COND", "ID_TAB", 17, "0;1500;6000", 3
    Nascosto f, "ID_COND", "=fCond()"
    Campi f, Array("COD_TAB|Codice tabella|2.5|T", "NRO_ORD|Ordine|1.5|N", "DESCRIZIONE|Descrizione|6.5|T", _
        "TIPO_TAB|Tipo|3|V|""GENERALE"";""SPECIALE"";""CONSUMO""", "TOT_TEORICO|Totale teorico|2|M", "ANNOTAZIONI|Note|6.5|T"), 0.3, 0.3, 2.6
    Etich f, acDetail, "La tabella GENERALE guida la proprieta' (totale generale del condomino); le SPECIALI si raccordano con le stesse unita'/proprietari.", _
        0.3, 3.9, 9.5, 1.2, False, C_BLU, , 8
    SottoForm f, "sfMill", "P05_MAST_TB07_Frm_02_SUB_MILL", 9.8, 0.3, 17, 9.2, , "ID_TAB", "ID_TAB"
    Etich f, acDetail, "Quadratura di tutte le tabelle del condominio", 0.3, 9.7, 12, 0.5, True, C_BLU
    SottoForm f, "sfQuadr", "P05_MAST_TB06_Frm_01_SUB_QUADR", 0.3, 10.2, 26.5, 4
    SalvaForm f, "P05_MAST_TB06_Frm_02_TABELLE"

    ' ---------------- F05 PROSPETTO MILLESIMI ----------------
    Passo "P05_MAST_TB00_Frm_02_PROSPETTO_MILL"
    Set f = NuovaForm("", "Prospetto millesimi", 0, 28)
    Titolo f, "PROSPETTO MILLESIMI: PROPRIETARI x TABELLE (con totale generale) E UNITA' x TABELLE"
    Set t = CreateControl(f.Name, acTabCtl, acDetail, "", "", cm(0.2), cm(0.2), cm(27.5), cm(15))
    t.Name = "tabPag"
    t.Pages(0).Caption = "Proprietari x tabelle": t.Pages(1).Caption = "Unita' x tabelle"
    SottoForm f, "sfXProp", "Query.P05_MAST_TB05_QrySlc_06_MILL_XTAB", 0.4, 1.1, 27, 13.8, t.Pages(0).Name
    SottoForm f, "sfXUnita", "Query.P05_MAST_TB04_QrySlc_04_MILL_UNITA_XTAB", 0.4, 1.1, 27, 13.8, t.Pages(1).Name
    SalvaForm f, "P05_MAST_TB00_Frm_02_PROSPETTO_MILL"

    ' ---------------- F06 PIANO DEI CONTI ----------------
    Passo "P05_MAST_TB08_Frm_01_PIANO_CONTI"
    Set f = NuovaForm("P05_MAST_TB08_QrySlc_03_PIANO", "Piano dei conti dell'esercizio", 1, 26)
    Titolo f, "PIANO DEI CONTI DELL'ESERCIZIO (U=spesa ripartita, E=entrata/quote, F=finanziario)"
    f.Tag = "PREVENTIVO,ATTIVO"
    f.OnLoad = "=ProteggiForm(""P05_MAST_TB08_Frm_01_PIANO_CONTI"")"
    Nascosto f, "ID_ESER", "=fEser()"
    Griglia f, Array("NRO_ORD|Ord.|1|N", "COD_CONTO|Conto|1.6|T", "DESCRIZIONE|Descrizione|7.5|T", "TIPO_CONTO|Tipo|1.2|V|""U"";""E"";""F""", _
        "GRUPPO|Gruppo / titolo di spesa|6.5|T", "ID_TAB|Tabella di riparto|6|C|P05_MAST_TB06_QrySlc_01_TABELLE_COND#3#0;1500;6000", "ANNOTAZIONI|Note|1.8|T"), , , 1.6
    Set c = Etich(f, acHeader, " ", 14, 0.7, 7, 0.45, True, C_AZZ): c.Name = "lblStato"
    Pulsante f, acHeader, "cmdCopia", "Copia piano da altro esercizio...", "=CopiaPianoDaPrecedente()", 21.2, 0.15, 4.5, 0.6
    SalvaForm f, "P05_MAST_TB08_Frm_01_PIANO_CONTI"

    ' ---------------- F07 PREVENTIVO ----------------
    Passo "P05_MAST_TB09_Frm_01_SUB_TOT_TAB"
    Set f = NuovaForm("P05_MAST_TB09_QrySlc_03_PREV_TOT_TAB", "Totali per tabella", 2)
    Griglia f, Array("COD_TABELLA|Tabella|1.8|L", "TABELLA|Descrizione|6.5|L", "TOTALE|Totale|2.5|E")
    f.AllowEdits = False: f.AllowAdditions = False: f.AllowDeletions = False
    SalvaForm f, "P05_MAST_TB09_Frm_01_SUB_TOT_TAB"

    Passo "P05_MAST_TB09_Frm_02_PREVENTIVO"
    g = Array("ID_CONTO|Conto|5.5|C|P05_MAST_TB08_QrySlc_02_CONTI_SPESA#3#0;1000;5000", "GRUPPO|Gruppo|5|L", "NRO_RIGA|Riga|1|N", "DESCRIZIONE|Descrizione voce|9|T", "IMPORTO|Importo|2.6|E")
    Set f = NuovaForm("P05_MAST_TB09_QrySlc_01_PREVENTIVO", "Preventivo", 1, 26)
    Titolo f, "PREVENTIVO DELL'ESERCIZIO (voci per conto; il riparto segue la tabella del conto)"
    f.Tag = "PREVENTIVO"
    f.OnLoad = "=ProteggiForm(""P05_MAST_TB09_Frm_02_PREVENTIVO"")"
    Griglia f, g, , , 1.6
    Set c = Etich(f, acHeader, " ", 9, 0.7, 7.5, 0.45, True, C_AZZ): c.Name = "lblStato"
    Pulsante f, acHeader, "cmdRip", "Calcola riparto", "=CalcolaRipartoPrev()", 16.6, 0.12, 2.8, 0.6
    Pulsante f, acHeader, "cmdVedi", "Vedi riparto", "=ApriForm(""P05_MAST_TB00_Frm_03_RIPARTO"",""P"")", 19.5, 0.12, 2.3, 0.6
    Pulsante f, acHeader, "cmdAttiva", "Approva e attiva", "=AttivaEsercizio()", 21.9, 0.12, 2.7, 0.6
    f.Section(acFooter).Height = cm(4.2)
    Totale f, acFooter, g, 4, "IMPORTO", 0.1, "TOTALE PREVENTIVO:"
    SottoForm f, "sfTotTab", "P05_MAST_TB09_Frm_01_SUB_TOT_TAB", 0.3, 0.1, 12.5, 4
    Pulsante f, acFooter, "cmdStampa", "Stampa preventivo", "=ApriReport(""P05_MAST_TB09_Rpt_02_PREVENTIVO"")", 21.5, 0.8, 3.5, 0.6
    SalvaForm f, "P05_MAST_TB09_Frm_02_PREVENTIVO"

    ' ---------------- F08 RIPARTO (P/C secondo fTipoRip) ----------------
    Passo "P05_MAST_TB00_Frm_03_RIPARTO"
    Set f = NuovaForm("", "Riparto", 0, 28)
    Titolo f, "RIPARTO PER CONDOMINO (preventivo o consuntivo secondo la scelta dal menu)"
    Set t = CreateControl(f.Name, acTabCtl, acDetail, "", "", cm(0.2), cm(0.2), cm(27.5), cm(15))
    t.Name = "tabPag"
    t.Pages.Add
    t.Pages(0).Caption = "Condomini x tabelle": t.Pages(1).Caption = "Dettaglio unita' / conti": t.Pages(2).Caption = "Quadratura per conto"
    SottoForm f, "sfXtab", "Query.P05_MAST_TB12_QrySlc_06_RIP_XTAB", 0.4, 1.1, 27, 13.8, t.Pages(0).Name
    SottoForm f, "sfDett", "Query.P05_MAST_TB12_QrySlc_02_RIP_ELENCO", 0.4, 1.1, 27, 13.8, t.Pages(1).Name
    SottoForm f, "sfQuadr", "Query.P05_MAST_TB12_QrySlc_03_RIP_QUADRATURA", 0.4, 1.1, 27, 13.8, t.Pages(2).Name
    Set c = Testo(f, acHeader, "=IIf(fTipoRip()=""P"",""RIPARTO PREVENTIVO"",""RIPARTO CONSUNTIVO"")", 14, 0.1, 6, 0.55)
    c.BackStyle = 0: c.BorderStyle = 0: c.ForeColor = C_BIANCO: c.FontBold = True: c.FontSize = 12: c.Locked = True
    Pulsante f, acHeader, "cmdRicalcola", "Ricalcola", "=CalcolaRiparto(fTipoRip())", 20.5, 0.12, 2.2, 0.6
    Pulsante f, acHeader, "cmdStampa", "Stampa", "=ApriReport(IIf(fTipoRip()=""P"",""P05_MAST_TB12_Rpt_01_RIPARTO_PREVENTIVO"",""P05_MAST_TB12_Rpt_02_RIPARTO_CONSUNTIVO""))", 22.8, 0.12, 2.2, 0.6
    SalvaForm f, "P05_MAST_TB00_Frm_03_RIPARTO"

    ' ---------------- F09 MASTRO ----------------
    Passo "P05_MAST_TB10_Frm_01_MASTRO"
    g = Array("DATA_MOV|Data|2.2|D", "NRO_REG|Reg.|1.1|N", "ID_CONTO|Conto|4.3|C|P05_MAST_TB08_QrySlc_01_CONTI_ESER#4#0;1000;5000;500", "DESCRIZIONE|Descrizione operazione|8.6|T", _
              "ENTRATA|Entrate|2.3|E", "USCITA|Uscite|2.3|E", "ID_SOGG|Condomino (versamenti)|4.2|C|P05_MAST_TB03_QrySlc_02_SOGG_COND#3#0;5000;1800", "RIF_DOCUMENTO|Rif. doc.|2|T")
    Set f = NuovaForm("P05_MAST_TB10_QrySlc_01_MASTRO", "Mastro", 1, 28)
    Titolo f, "MASTRO DELL'ESERCIZIO (registrazioni di cassa/banca per conto)"
    f.Tag = "ATTIVO"
    f.OnLoad = "=ProteggiForm(""P05_MAST_TB10_Frm_01_MASTRO"")"
    Nascosto f, "ID_ESER", "=fEser()"
    Griglia f, g, , , 1.6
    f.Controls("DATA_MOV").DefaultValue = "=Date()"
    f.Controls("NRO_REG").DefaultValue = "=Nz(DMax(""NRO_REG"",""P05_MAST_TB10_MASTRO"",""ID_ESER="" & fEser()),0)+1"
    Set c = Etich(f, acHeader, " ", 13, 0.7, 7, 0.45, True, C_AZZ): c.Name = "lblStato"
    Etich f, acHeader, "Filtra conto:", 19.2, 0.15, 2.1, 0.5, True, C_BIANCO
    Set c = Combo(f, acHeader, "", "P05_MAST_TB08_QrySlc_01_CONTI_ESER", 3, "0;1000;5000", 21.3, 0.12, 4)
    c.Name = "cboFiltroConto": c.AfterUpdate = "=FiltraMastro()"
    f.Section(acFooter).Height = cm(0.9)
    Totale f, acFooter, g, 4, "ENTRATA", 0.1, "Totali:"
    Totale f, acFooter, g, 5, "USCITA", 0.1
    Set c = Testo(f, acFooter, "=Sum(Nz([ENTRATA],0))-Sum(Nz([USCITA],0))", ColX(g, 6), 0.1, 3, 0.5, "#,##0.00", True)
    c.FontBold = True
    Etich f, acFooter, "<- saldo (entrate - uscite)", ColX(g, 6) + 3.1, 0.1, 4.5, 0.5
    SalvaForm f, "P05_MAST_TB10_Frm_01_MASTRO"

    ' ---------------- F11 CONSUNTIVO ----------------
    Passo "P05_MAST_TB08_Frm_02_CONSUNTIVO"
    g = Array("COD_CONTO|Conto|1.4|L", "DESCRIZIONE|Descrizione|7|L", "TIPO_CONTO|T|0.6|L", "COD_TAB|Tabella|1.6|L", "PREVENTIVO|Preventivo|2.6|E", _
              "ENTRATE|Entrate mastro|2.6|E", "USCITE|Uscite mastro|2.6|E", "CONSUNTIVO|Consuntivo|2.6|E", "SCOSTAMENTO|Scostamento|2.6|E")
    Set f = NuovaForm("P05_MAST_TB08_QrySlc_04_CONSUNTIVO_CONTI", "Consuntivo", 1, 26)
    Titolo f, "CONSUNTIVO: PREVENTIVO vs MASTRO PER CONTO"
    f.AllowEdits = False: f.AllowAdditions = False: f.AllowDeletions = False
    Griglia f, g, , , 1.6
    Pulsante f, acHeader, "cmdRip", "Calcola riparto consuntivo", "=CalcolaRipartoCons()", 13.5, 0.12, 4, 0.6
    Pulsante f, acHeader, "cmdVedi", "Vedi riparto", "=ApriForm(""P05_MAST_TB00_Frm_03_RIPARTO"",""C"")", 17.6, 0.12, 2.3, 0.6
    Pulsante f, acHeader, "cmdChiudi", "Chiudi esercizio", "=ChiudiEsercizio()", 20, 0.12, 2.8, 0.6
    Pulsante f, acHeader, "cmdStampa", "Stampa", "=ApriReport(""P05_MAST_TB08_Rpt_01_CONSUNTIVO"")", 22.9, 0.12, 2, 0.6
    f.Section(acFooter).Height = cm(1.5)
    Set c = Testo(f, acFooter, "=Sum(IIf([TIPO_CONTO]=""U"",[PREVENTIVO],0))", ColX(g, 4), 0.1, 2.6, 0.5, "#,##0.00", True)
    Set c = Testo(f, acFooter, "=Sum([ENTRATE])", ColX(g, 5), 0.1, 2.6, 0.5, "#,##0.00", True)
    Set c = Testo(f, acFooter, "=Sum([USCITE])", ColX(g, 6), 0.1, 2.6, 0.5, "#,##0.00", True)
    Set c = Testo(f, acFooter, "=Sum(IIf([TIPO_CONTO]=""U"",[CONSUNTIVO],0))", ColX(g, 7), 0.1, 2.6, 0.5, "#,##0.00", True)
    Set c = Testo(f, acFooter, "=Sum(IIf([TIPO_CONTO]=""U"",[SCOSTAMENTO],0))", ColX(g, 8), 0.1, 2.6, 0.5, "#,##0.00", True)
    Etich f, acFooter, "Totali (spese = conti U):", 4, 0.1, 6, 0.5, True
    Set c = Testo(f, acFooter, "=Sum([ENTRATE])-Sum([USCITE])", ColX(g, 6), 0.75, 2.6, 0.5, "#,##0.00", True)
    Etich f, acFooter, "Saldo di cassa (entrate - uscite):", 4, 0.75, 6, 0.5, True
    SalvaForm f, "P05_MAST_TB08_Frm_02_CONSUNTIVO"

    ' ---------------- F12 SITUAZIONE CONDOMINI ----------------
    Passo "P05_MAST_TB11_Frm_02_SITUAZIONE"
    g = Array("DENOMINAZIONE|Condomino|7|L", "SALDO_INIZIALE|Saldo iniziale|2.6|E", "QUOTA_PREVENTIVO|Quota preventivo|2.6|E", "RATA|Rata|2.2|E", _
              "QUOTA_CONSUNTIVO|Quota consuntivo|2.6|E", "VERSATO|Versato|2.6|E", "SALDO_PREVENTIVO|Saldo su prev.|2.6|E", "SALDO_CONSUNTIVO|Saldo su cons.|2.6|E")
    Set f = NuovaForm("P05_MAST_TB11_QrySlc_01_SITUAZIONE", "Situazione condomini", 1, 27)
    Titolo f, "SITUAZIONE CONDOMINI (saldo positivo = debito del condomino)"
    f.AllowEdits = False: f.AllowAdditions = False: f.AllowDeletions = False
    Griglia f, g, , , 1.6
    Pulsante f, acHeader, "cmdStampa", "Stampa situazione", "=ApriReport(""P05_MAST_TB11_Rpt_01_SITUAZIONE"")", 22.5, 0.12, 3.3, 0.6
    f.Section(acFooter).Height = cm(0.8)
    For i = 1 To 7
        Totale f, acFooter, g, i, Split(g(i), "|")(0), 0.1
    Next
    SalvaForm f, "P05_MAST_TB11_Frm_02_SITUAZIONE"

    ' ---------------- F10 SCHEDA PROPRIETARIO ----------------
    Passo "P05_MAST_TB05_Frm_03_SUB_TIT"
    Set f = NuovaForm("P05_MAST_TB05_QrySlc_09_TIT_SOGG", "Proprieta'", 2)
    Griglia f, Array("ID_UNITA|Unita'|2.2|C|P05_MAST_TB04_QrySlc_02_UNITA_COND#5#0;1500;1000;1200;1800", "TORRE_SCALA|Torre|1.4|L", "INTERNO|Interno|1.6|L", _
        "TIPO_UNITA|Tipo|1.8|L", "RUOLO|Ruolo|2.8|V|""PROPRIETARIO"";""USUFRUTTUARIO"";""CONDUTTORE""", "QUOTA_PERC|Quota %|1.5|P", _
        "DATA_INGRESSO|Ingresso|2.2|D", "DATA_USCITA|Uscita|2.2|D", "ANNOTAZIONI|Note|6|T")
    Nascosto f, "ID_SOGG", "=fSogg()"
    SalvaForm f, "P05_MAST_TB05_Frm_03_SUB_TIT"

    Passo "P05_MAST_TB12_Frm_SUB_RIP_P_C"
    g = Array("COD_CONTO|Conto|1.3|L", "CONTO|Descrizione|6.5|L", "COD_TAB|Tabella|1.6|L", "IMP_CONTO|Importo conto|2.6|E", _
              "MILL_EFFETTIVI|Millesimi|2.2|M", "QUOTA|Quota condomino|2.8|E")
    For i = 1 To 2
        Set f = NuovaForm(IIf(i = 1, "P05_MAST_TB12_QrySlc_08_RIP_P_SOGG", "P05_MAST_TB12_QrySlc_07_RIP_C_SOGG"), "Riparto", 1, 18)
        f.AllowEdits = False: f.AllowAdditions = False: f.AllowDeletions = False
        Griglia f, g, , , 0.1
        f.Section(acHeader).Height = cm(0.65)
        f.Section(acFooter).Height = cm(0.7)
        Totale f, acFooter, g, 5, "QUOTA", 0.1, IIf(i = 1, "Totale preventivo:", "Totale consuntivo:")
        SalvaForm f, IIf(i = 1, "P05_MAST_TB12_Frm_02_SUB_RIP_P", "P05_MAST_TB12_Frm_01_SUB_RIP_C")
    Next

    Passo "P05_MAST_TB10_Frm_02_SUB_VERS"
    g = Array("DATA_MOV|Data|2.2|D", "NRO_REG|Reg.|1|N", "COD_CONTO|Conto|1.2|L", "DESCRIZIONE|Descrizione|9.5|L", "NETTO|Importo|2.6|E")
    Set f = NuovaForm("P05_MAST_TB10_QrySlc_05_VERS_SOGG", "Versamenti", 1, 18)
    f.AllowEdits = False: f.AllowAdditions = False: f.AllowDeletions = False
    Griglia f, g, , , 0.1
    f.Section(acHeader).Height = cm(0.65)
    f.Section(acFooter).Height = cm(0.7)
    Totale f, acFooter, g, 4, "NETTO", 0.1, "Totale versato:"
    SalvaForm f, "P05_MAST_TB10_Frm_02_SUB_VERS"

    Passo "P05_MAST_TB11_Frm_01_SUB_SIT"
    Set f = NuovaForm("P05_MAST_TB11_QrySlc_03_SIT_SOGG", "Situazione", 0, 10, False)
    f.AllowEdits = False: f.AllowAdditions = False: f.AllowDeletions = False
    f.NavigationButtons = False
    Campi f, Array("SALDO_INIZIALE|Saldo iniziale (anno prec.)|2.8|E", "QUOTA_PREVENTIVO|Quota preventivo|2.8|E", "RATA|Rata (saldo+prev./rate)|2.8|E", _
        "QUOTA_CONSUNTIVO|Quota consuntivo|2.8|E", "VERSATO|Versato nell'esercizio|2.8|E", "SALDO_PREVENTIVO|Saldo su preventivo|2.8|E", _
        "SALDO_CONSUNTIVO|Saldo su consuntivo|2.8|E"), 0.2, 0.2, 5
    SalvaForm f, "P05_MAST_TB11_Frm_01_SUB_SIT"

    Passo "P05_MAST_TB03_Frm_02_SCHEDA_PROPRIETARIO"
    Set f = NuovaForm("P05_MAST_TB03_QrySlc_03_SOGG_COND", "Scheda proprietario", 0, 28)
    Titolo f, "SCHEDA PROPRIETARIO: proprieta', millesimi, preventivo, mastro, consuntivo"
    f.OnCurrent = "=SchedaCurrent()"
    f.AllowAdditions = False
    Cerca f, "P05_MAST_TB03_QrySlc_02_SOGG_COND", "ID_SOGG", 19, "0;5000;1800", 3
    Nascosto f, "ID_SOGG"
    Set c = Testo(f, acDetail, "DENOMINAZIONE", 0.3, 0.15, 10, 0.65): c.FontSize = 13: c.FontBold = True: c.ForeColor = C_BLU
    Campi f, Array("COD_SOGG|Codice|3|L", "COD_FISCALE|C.F. / P.IVA|4|T"), 10.8, 0.15, 2.3
    Campi f, Array("INDIRIZZO|Indirizzo|5.5|T", "TELEFONO|Telefono / cell.|3|T"), 18.6, 0.15, 2.5
    Set c = Testo(f, acDetail, "CELLULARE", 24.7, 0.73, 3, 0.5)
    Set t = CreateControl(f.Name, acTabCtl, acDetail, "", "", cm(0.2), cm(1.5), cm(27.5), cm(12.8))
    t.Name = "tabPag"
    For i = 1 To 4: t.Pages.Add: Next
    t.Pages(0).Caption = "1. Proprieta' e ingresso/uscita"
    t.Pages(1).Caption = "2. Millesimi per tabella"
    t.Pages(2).Caption = "3. Riparto preventivo"
    t.Pages(3).Caption = "4. Mastro: versamenti"
    t.Pages(4).Caption = "5. Riparto consuntivo"
    t.Pages(5).Caption = "6. Situazione"
    SottoForm f, "sfTit", "P05_MAST_TB05_Frm_03_SUB_TIT", 0.4, 2.4, 27, 11.6, t.Pages(0).Name
    Etich f, acDetail, "Proprieta' x tabelle (millesimi x quota di possesso alla data di riferimento)", 0.4, 2.4, 20, 0.5, True, C_BLU, t.Pages(1).Name
    SottoForm f, "sfMillUnita", "Query.P05_MAST_TB05_QrySlc_08_MILL_XTAB_UNITA", 0.4, 2.9, 27, 7.3, t.Pages(1).Name
    Etich f, acDetail, "Totale per tabella e TOTALE GENERALE (tabella generale)", 0.4, 10.4, 20, 0.5, True, C_BLU, t.Pages(1).Name
    SottoForm f, "sfMillTot", "Query.P05_MAST_TB05_QrySlc_07_MILL_XTAB_TOT", 0.4, 10.9, 27, 3.1, t.Pages(1).Name
    SottoForm f, "sfRipP", "P05_MAST_TB12_Frm_02_SUB_RIP_P", 0.4, 2.4, 19, 11.6, t.Pages(2).Name
    SottoForm f, "sfVers", "P05_MAST_TB10_Frm_02_SUB_VERS", 0.4, 2.4, 19, 11.6, t.Pages(3).Name
    SottoForm f, "sfRipC", "P05_MAST_TB12_Frm_01_SUB_RIP_C", 0.4, 2.4, 19, 11.6, t.Pages(4).Name
    SottoForm f, "sfSit", "P05_MAST_TB11_Frm_01_SUB_SIT", 0.4, 2.4, 11, 5.5, t.Pages(5).Name
    Pulsante f, acDetail, "cmdStpP", "Stampa riparto preventivo", "=ApriReport(""P05_MAST_TB12_Rpt_01_RIPARTO_PREVENTIVO"")", 20, 2.4, 6, 0.7
    Pulsante f, acDetail, "cmdStpC", "Stampa riparto consuntivo", "=ApriReport(""P05_MAST_TB12_Rpt_02_RIPARTO_CONSUNTIVO"")", 20, 3.3, 6, 0.7
    Pulsante f, acDetail, "cmdStpM", "Stampa prospetto millesimi", "=ApriReport(""P05_MAST_TB05_Rpt_02_PROPRIETARI_MILLESIMI"")", 20, 4.2, 6, 0.7
    SalvaForm f, "P05_MAST_TB03_Frm_02_SCHEDA_PROPRIETARIO"

    CreaMenu
    L "Maschere create"
End Sub

Private Sub CreaMenu()
    Dim f As Form, c As Control, y As Double, x As Double
    Passo "P05_MAST_TB00_Frm_01_MENU"
    Set f = NuovaForm("", "MASTER - Gestione Condomini", 0, 27.5)
    f.Section(acHeader).Height = cm(2.4)
    f.OnOpen = "=Avvio()"
    f.OnLoad = "=MenuApri()"
    f.NavigationButtons = False
    f.Modal = False
    Etich f, acHeader, "MASTER  -  Gestione Condomini  (multicondominio / multianno)", 0.3, 0.1, 20, 0.7, True, C_BIANCO, , 15
    Etich f, acHeader, "Condominio:", 0.3, 1, 2.2, 0.5, True, C_BIANCO
    Set c = Combo(f, acHeader, "", "P05_MAST_TB01_QrySlc_01_CONDOMINI", 3, "0;2000;5500", 2.5, 0.95, 6.5)
    c.Name = "cboCond": c.AfterUpdate = "=MenuCambiaCond()"
    Etich f, acHeader, "Esercizio:", 9.5, 1, 1.9, 0.5, True, C_BIANCO
    Set c = Combo(f, acHeader, "", "P05_MAST_TB02_QrySlc_01_ESERCIZI_COND", 4, "0;1000;1800;5000", 11.4, 0.95, 4)
    c.Name = "cboEser": c.AfterUpdate = "=MenuCambiaEser()"
    Set c = Testo(f, acHeader, "=fDescrCorrente()", 0.3, 1.7, 26.8, 0.5)
    c.Name = "txtCorrente": c.BackStyle = 0: c.BorderStyle = 0: c.ForeColor = C_AZZ: c.Locked = True: c.TabStop = False: c.FontBold = True

    ' colonna 1
    x = 0.3: y = 0.3
    Etich f, acDetail, "1. ANAGRAFICA", x, y, 6, 0.6, True, C_BLU, , 11
    MB f, "Condomini ed esercizi", "=ApriForm(""P05_MAST_TB01_Frm_01_CONDOMINI"")", x, y + 0.8
    MB f, "Anagrafica MASTER soggetti", "=ApriForm(""P05_MAST_TB03_Frm_01_SOGGETTI"")", x, y + 1.6
    MB f, "Unita' immobiliari", "=ApriForm(""P05_MAST_TB04_Frm_01_UNITA"")", x, y + 2.4
    MB f, "SCHEDA PROPRIETARIO", "=ApriForm(""P05_MAST_TB03_Frm_02_SCHEDA_PROPRIETARIO"")", x, y + 3.2
    Etich f, acDetail, "Stampe", x, y + 4.3, 6, 0.5, True, C_BLU
    MB f, "Anagrafica proprietari", "=ApriReport(""P05_MAST_TB03_Rpt_01_ANAGRAFICA"")", x, y + 4.9

    ' colonna 2
    x = 7.1
    Etich f, acDetail, "2. MILLESIMI", x, y, 6, 0.6, True, C_BLU, , 11
    MB f, "Tabelle millesimali e quadrature", "=ApriForm(""P05_MAST_TB06_Frm_02_TABELLE"")", x, y + 0.8
    MB f, "Prospetto proprietari x tabelle", "=ApriForm(""P05_MAST_TB00_Frm_02_PROSPETTO_MILL"")", x, y + 1.6
    Etich f, acDetail, "Stampe", x, y + 4.3, 6, 0.5, True, C_BLU
    MB f, "Tabelle millesimali", "=ApriReport(""P05_MAST_TB06_Rpt_01_TABELLE_MILLESIMALI"")", x, y + 4.9
    MB f, "Proprietari: millesimi e totale gen.", "=ApriReport(""P05_MAST_TB05_Rpt_02_PROPRIETARI_MILLESIMI"")", x, y + 5.7

    ' colonna 3
    x = 13.9
    Etich f, acDetail, "3. PREVENTIVO", x, y, 6, 0.6, True, C_BLU, , 11
    MB f, "Piano dei conti dell'anno", "=ApriForm(""P05_MAST_TB08_Frm_01_PIANO_CONTI"")", x, y + 0.8
    MB f, "Preventivo", "=ApriForm(""P05_MAST_TB09_Frm_02_PREVENTIVO"")", x, y + 1.6
    MB f, "Calcola riparto preventivo", "=CalcolaRipartoPrev()", x, y + 2.4
    MB f, "Riparto preventivo", "=ApriForm(""P05_MAST_TB00_Frm_03_RIPARTO"",""P"")", x, y + 3.2
    MB f, "APPROVA E ATTIVA ESERCIZIO", "=AttivaEsercizio()", x, y + 4.0
    Etich f, acDetail, "Stampe", x, y + 4.9, 6, 0.5, True, C_BLU
    MB f, "Preventivo", "=ApriReport(""P05_MAST_TB09_Rpt_02_PREVENTIVO"")", x, y + 5.5
    MB f, "Riparto preventivo", "=ApriReport(""P05_MAST_TB12_Rpt_01_RIPARTO_PREVENTIVO"")", x, y + 6.3

    ' colonna 4
    x = 20.7
    Etich f, acDetail, "4. MASTRO E CONSUNTIVO", x, y, 6.5, 0.6, True, C_BLU, , 11
    MB f, "Mastro (registrazioni)", "=ApriForm(""P05_MAST_TB10_Frm_01_MASTRO"")", x, y + 0.8
    MB f, "Consuntivo", "=ApriForm(""P05_MAST_TB08_Frm_02_CONSUNTIVO"")", x, y + 1.6
    MB f, "Calcola riparto consuntivo", "=CalcolaRipartoCons()", x, y + 2.4
    MB f, "Riparto consuntivo", "=ApriForm(""P05_MAST_TB00_Frm_03_RIPARTO"",""C"")", x, y + 3.2
    MB f, "Situazione condomini", "=ApriForm(""P05_MAST_TB11_Frm_02_SITUAZIONE"")", x, y + 4.0
    MB f, "CHIUDI ESERCIZIO (consuntivo)", "=ChiudiEsercizio()", x, y + 4.8
    Etich f, acDetail, "Stampe", x, y + 5.7, 6, 0.5, True, C_BLU
    MB f, "Giornale di cassa", "=ApriReport(""P05_MAST_TB10_Rpt_01_GIORNALE"")", x, y + 6.3
    MB f, "Mastro per conto", "=ApriReport(""P05_MAST_TB10_Rpt_02_MASTRO"")", x, y + 7.1
    MB f, "Consuntivo", "=ApriReport(""P05_MAST_TB08_Rpt_01_CONSUNTIVO"")", x, y + 7.9
    MB f, "Riparto consuntivo", "=ApriReport(""P05_MAST_TB12_Rpt_02_RIPARTO_CONSUNTIVO"")", x, y + 8.7
    MB f, "Situazione condomini", "=ApriReport(""P05_MAST_TB11_Rpt_01_SITUAZIONE"")", x, y + 9.5

    ' servizio
    Etich f, acDetail, "Esercizi", 0.3, 7.5, 6, 0.5, True, C_BLU
    MB f, "Nuovo esercizio (anno succ.)", "=NuovoEsercizio()", 0.3, 8.1
    MB f, "Riapri esercizio (stato prec.)", "=RiapriEsercizio()", 0.3, 8.9
    Etich f, acDetail, "Flusso annuale:  piano dei conti -> preventivo -> riparto preventivo -> APPROVA E ATTIVA -> mastro -> " & _
         "consuntivo -> riparto consuntivo -> CHIUDI (saldi riportati all'anno successivo)", 7.1, 10.4, 20, 0.9, False, C_BLU, , 8
    f.Section(acDetail).Height = cm(11.4)
    SalvaForm f, "P05_MAST_TB00_Frm_01_MENU"
End Sub

Private Sub MB(f As Form, ByVal testo As String, ByVal azione As String, ByVal x As Double, ByVal y As Double)
    Static n As Integer
    n = n + 1
    Pulsante f, acDetail, "cmd" & Format(n, "00"), testo, azione, x, y, 6.4, 0.7
End Sub

' =====================================================================
'  REPORT
' =====================================================================
Private Function NuovoReport(ByVal src As String, ByVal titolo As String, Optional ByVal orizzontale As Boolean = False) As Report
    Dim r As Report, c As Control, w As Double
    Set r = CreateReport()
    r.RecordSource = src
    r.Caption = titolo
    If orizzontale Then r.Printer.Orientation = acPRORLandscape
    r.Printer.TopMargin = cm(1): r.Printer.BottomMargin = cm(1)
    r.Printer.LeftMargin = cm(1): r.Printer.RightMargin = cm(1)
    w = IIf(orizzontale, 27.5, 18.9)
    r.Width = cm(w)
    DoCmd.RunCommand acCmdReportHdrFtr
    Etich r, acHeader, titolo, 0, 0, w, 0.8, True, C_BLU, , 15
    Set c = Testo(r, acHeader, "=fDescrCorrente()", 0, 0.85, w, 0.5)
    c.FontBold = True
    r.Section(acHeader).Height = cm(1.5)
    Set c = Testo(r, acPageFooter, "=""Stampato il "" & Format(Now(),""dd/mm/yyyy hh:nn"") & ""  -  MASTER Gestione Condomini""", 0, 0.1, 12, 0.45)
    c.FontSize = 7
    Set c = Testo(r, acPageFooter, "=""Pagina "" & [Page] & "" di "" & [Pages]", w - 4, 0.1, 4, 0.45)
    c.FontSize = 7: c.TextAlign = 3
    r.Section(acPageFooter).Height = cm(0.6)
    Set NuovoReport = r
End Function

Private Sub SalvaReport(r As Report, ByVal nome As String)
    Dim tmp As String
    tmp = r.Name
    DoCmd.Close acReport, tmp, acSaveYes
    On Error Resume Next
    DoCmd.DeleteObject acReport, nome
    On Error GoTo 0
    DoCmd.Rename nome, acReport, tmp
    L "  report " & nome
End Sub

Private Function Gruppo(r As Report, ByVal espr As String, ByVal testata As Boolean, ByVal piede As Boolean) As Integer
    Gruppo = CreateGroupLevel(r.Name, espr, testata, piede)
End Function

Private Function SezT(ByVal livello As Integer) As Integer
    SezT = 5 + 2 * livello
End Function

Private Function SezP(ByVal livello As Integer) As Integer
    SezP = 6 + 2 * livello
End Function

Private Sub Linea(r As Report, ByVal sez As Integer, ByVal y As Double, ByVal w As Double)
    Dim c As Control
    Set c = CreateReportControl(r.Name, acLine, sez, "", "", 0, cm(y), cm(w), 0)
    c.BorderColor = C_BLU
End Sub

Private Sub CreaReport()
    Dim r As Report, g As Variant, k As Integer, c As Control, i As Integer

    ' ---------- R01 ANAGRAFICA PROPRIETARI ----------
    Passo "P05_MAST_TB03_Rpt_01_ANAGRAFICA"
    Set r = NuovoReport("P05_MAST_TB03_QrySlc_04_ANAGRAFICA_STAMPA", "Anagrafica proprietari e proprieta'")
    k = Gruppo(r, "DENOMINAZIONE", True, False)
    Gruppo r, "SUB_NUM", False, False
    Set c = Testo(r, SezT(k), "DENOMINAZIONE", 0, 0.15, 8, 0.55): c.FontBold = True: c.FontSize = 10
    Testo r, SezT(k), "=""C.F./P.IVA: "" & [COD_FISCALE] & ""  "" & [PARTITA_IVA]", 8.2, 0.15, 10.5, 0.5
    Testo r, SezT(k), "=[INDIRIZZO] & "" "" & [CAP] & "" "" & [COMUNE] & ""   Tel. "" & [TELEFONO] & "" "" & [CELLULARE] & ""   "" & [EMAIL]", 0, 0.7, 18.8, 0.5
    Linea r, SezT(k), 0.1, 18.9
    g = Array("COD_UNITA|Unita'|1.8|T", "TORRE_SCALA|Torre|1.5|T", "INTERNO|Interno|1.8|T", "TIPO_UNITA|Tipo|2.2|T", "RUOLO|Ruolo|3|T", _
              "QUOTA_PERC|Quota %|1.5|P", "DATA_INGRESSO|Ingresso|2.2|D", "DATA_USCITA|Uscita|2.2|D", "STATO_TIT|Stato|2|T")
    Griglia r, g, 0.3, acPageHeader
    SalvaReport r, "P05_MAST_TB03_Rpt_01_ANAGRAFICA"

    ' ---------- R02 TABELLE MILLESIMALI ----------
    Passo "P05_MAST_TB06_Rpt_01_TABELLE_MILLESIMALI"
    Set r = NuovoReport("P05_MAST_TB06_QrySlc_04_TABELLE_STAMPA", "Tabelle millesimali")
    k = Gruppo(r, "NRO_ORD", True, True)
    Gruppo r, "SUB_NUM", False, False
    Set c = Testo(r, SezT(k), "=[COD_TAB] & "" - "" & [TABELLA] & ""  ("" & [TIPO_TAB] & "")""", 0, 0.15, 18.9, 0.6)
    c.FontBold = True: c.FontSize = 11: c.ForeColor = C_BLU
    g = Array("COD_UNITA|Unita'|1.8|T", "TORRE_SCALA|Torre|1.4|T", "INTERNO|Interno|1.6|T", "TIPO_UNITA|Tipo|2|T", "PROPRIETARI|Proprietari attuali|9.3|T", "MILLESIMI|Millesimi|2.5|M")
    Griglia r, g, 0, SezT(k), 0.8
    r.Section(SezT(k)).Height = cm(1.35)
    Totale r, SezP(k), g, 5, "MILLESIMI", 0.1, "Totale tabella:"
    Testo r, SezP(k), "=""(teorico "" & Format([TOT_TEORICO],""#,##0.0000"") & "" - differenza "" & Format(Sum([MILLESIMI])-[TOT_TEORICO],""#,##0.0000"") & "")""", 4, 0.65, 14.9, 0.45
    SalvaReport r, "P05_MAST_TB06_Rpt_01_TABELLE_MILLESIMALI"

    ' ---------- R03 PROPRIETARI: MILLESIMI PER TABELLA E TOTALE GENERALE ----------
    Passo "P05_MAST_TB05_Rpt_01_SUB_TOT_TABELLE"
    Set r = CreateReport()
    r.RecordSource = "P05_MAST_TB05_QrySlc_05_MILL_SOGG_TAB"
    r.Width = cm(13)
    Gruppo r, "NRO_ORD", False, False
    g = Array("COD_TAB|Tabella|1.6|T", "TABELLA|Descrizione|7.5|T", "NR_UNITA|Unita'|1.2|N", "MILLESIMI|Millesimi|2.5|M")
    For i = 0 To 3
        Set c = Testo(r, acDetail, Split(g(i), "|")(0), ColX(g, i), 0, ColW(g, i), 0.45, FormatoTipo(Split(g(i), "|")(3)))
        c.FontSize = 8
        If i = 3 Then c.FontBold = True
    Next
    r.Section(acDetail).Height = cm(0.45)
    On Error Resume Next
    r.Section(acPageHeader).Height = 0: r.Section(acPageFooter).Height = 0
    On Error GoTo 0
    SalvaReport r, "P05_MAST_TB05_Rpt_01_SUB_TOT_TABELLE"

    Passo "P05_MAST_TB05_Rpt_02_PROPRIETARI_MILLESIMI"
    Set r = NuovoReport("P05_MAST_TB05_QrySlc_04_MILL_SOGG_DETT", "Proprietari: proprieta' e millesimi per tabella")
    k = Gruppo(r, "DENOMINAZIONE", True, True)
    i = Gruppo(r, "SUB_NUM", True, False)
    Gruppo r, "NRO_ORD", False, False
    Set c = Testo(r, SezT(k), "DENOMINAZIONE", 0, 0.1, 12, 0.6): c.FontBold = True: c.FontSize = 11: c.ForeColor = C_BLU
    Testo r, SezT(k), "ID_SOGG", 17, 0.1, 1, 0.4
    r.Controls("ID_SOGG").Visible = False
    Linea r, SezT(k), 0.05, 18.9
    Set c = Testo(r, SezT(i), "=""Unita' "" & [COD_UNITA] & ""  Torre "" & [TORRE_SCALA] & ""  Int. "" & [INTERNO] & ""  "" & [TIPO_UNITA] & IIf([QUOTA_PERC]<>100,""  (quota "" & [QUOTA_PERC] & ""%)"","""")", 0.4, 0, 14, 0.5)
    c.FontBold = True
    r.Section(SezT(i)).Height = cm(0.55)
    g = Array("COD_TAB|Tabella|1.8|T", "TABELLA|Descrizione tabella|8.5|T", "MILLESIMI|Millesimi unita'|2.5|M", "MILL_QUOTA|Millesimi quota|2.5|M")
    Griglia r, g, 1, acPageHeader
    Etich r, SezP(k), "Totali per tabella del proprietario:", 1, 0.05, 8, 0.45, True
    Set c = CreateReportControl(r.Name, acSubform, SezP(k), "", "", cm(1), cm(0.5), cm(13), cm(1))
    c.SourceObject = "Report.P05_MAST_TB05_Rpt_01_SUB_TOT_TABELLE"
    c.LinkMasterFields = "ID_SOGG": c.LinkChildFields = "ID_SOGG"
    c.CanGrow = True
    Set c = Testo(r, SezP(k), "=Sum(IIf([TIPO_TAB]=""GENERALE"",[MILL_QUOTA],0))", 14.5, 0.5, 2.8, 0.5, "#,##0.0000")
    c.FontBold = True: c.FontSize = 11
    Etich r, SezP(k), "TOTALE GENERALE:", 14.5, 0.05, 3.5, 0.45, True, C_BLU
    r.Section(SezP(k)).Height = cm(1.7)
    SalvaReport r, "P05_MAST_TB05_Rpt_02_PROPRIETARI_MILLESIMI"

    ' ---------- R04 PREVENTIVO ----------
    Passo "P05_MAST_TB09_Rpt_01_SUB_TOT_TABELLE"
    Set r = CreateReport()
    r.RecordSource = "P05_MAST_TB09_QrySlc_03_PREV_TOT_TAB"
    r.Width = cm(12)
    g = Array("COD_TABELLA|Tabella|1.8|T", "TABELLA|Descrizione|7|T", "TOTALE|Totale|2.6|E")
    For i = 0 To 2
        Set c = Testo(r, acDetail, Split(g(i), "|")(0), ColX(g, i), 0, ColW(g, i), 0.45, FormatoTipo(Split(g(i), "|")(3)))
        c.FontSize = 8
    Next
    r.Section(acDetail).Height = cm(0.45)
    On Error Resume Next
    r.Section(acPageHeader).Height = 0: r.Section(acPageFooter).Height = 0
    On Error GoTo 0
    SalvaReport r, "P05_MAST_TB09_Rpt_01_SUB_TOT_TABELLE"

    Passo "P05_MAST_TB09_Rpt_02_PREVENTIVO"
    Set r = NuovoReport("P05_MAST_TB09_QrySlc_02_PREV_STAMPA", "Preventivo spese di gestione")
    k = Gruppo(r, "GRUPPO", True, True)
    Gruppo r, "NRO_ORD", False, False
    Gruppo r, "NRO_RIGA", False, False
    Set c = Testo(r, SezT(k), "GRUPPO", 0, 0.1, 15, 0.55): c.FontBold = True: c.ForeColor = C_BLU
    g = Array("COD_CONTO|Conto|1.3|T", "CONTO|Conto descrizione|5|T", "DESCRIZIONE|Voce|7|T", "COD_TAB|Tabella|2|T", "IMPORTO|Importo|2.8|E")
    Griglia r, g, 0, acPageHeader
    Totale r, SezP(k), g, 4, "IMPORTO", 0.05, "Totale gruppo:"
    Totale r, acFooter, g, 4, "IMPORTO", 0.2, "TOTALE PREVENTIVO:"
    Etich r, acFooter, "Riepilogo per tabella di riparto", 0, 0.9, 8, 0.5, True, C_BLU
    Set c = CreateReportControl(r.Name, acSubform, acFooter, "", "", 0, cm(1.4), cm(12), cm(1))
    c.SourceObject = "Report.P05_MAST_TB09_Rpt_01_SUB_TOT_TABELLE": c.CanGrow = True
    SalvaReport r, "P05_MAST_TB09_Rpt_02_PREVENTIVO"

    ' ---------- R05 / R09 RIPARTI PER CONDOMINO ----------
    For i = 1 To 2
        mStep = IIf(i = 1, "P05_MAST_TB12_Rpt_01_RIPARTO_PREVENTIVO", "P05_MAST_TB12_Rpt_02_RIPARTO_CONSUNTIVO")
        Set r = NuovoReport(IIf(i = 1, "P05_MAST_TB12_QrySlc_09_RIP_P_STAMPA", "P05_MAST_TB12_QrySlc_10_RIP_C_STAMPA"), IIf(i = 1, "Riparto preventivo per condomino", "Riparto consuntivo per condomino"))
        k = Gruppo(r, "DENOMINAZIONE", True, True)
        r.GroupLevel(k).KeepTogether = 1
        Gruppo r, "NRO_ORD", False, False
        Set c = Testo(r, SezT(k), "DENOMINAZIONE", 0, 0.1, 12, 0.6): c.FontBold = True: c.FontSize = 11: c.ForeColor = C_BLU
        Linea r, SezT(k), 0.05, 18.9
        g = Array("COD_CONTO|Conto|1.3|T", "CONTO|Descrizione|6.2|T", "COD_TAB|Tabella|1.7|T", "IMP_CONTO|Importo conto|2.8|E", _
                  "MILL_EFFETTIVI|Millesimi|2.2|M", "QUOTA|Quota|2.8|E")
        Griglia r, g, 0, acPageHeader
        Totale r, SezP(k), g, 5, "QUOTA", 0.05, IIf(i = 1, "Totale quota preventivo:", "Totale quota consuntivo:")
        If i = 1 Then
            Testo r, SezP(k), "=""Saldo iniziale: "" & Format([SALDO_INIZIALE],""#,##0.00"") & ""   Versato: "" & Format([VERSATO],""#,##0.00"") & " & _
                  """   RATA: "" & Format([RATA],""#,##0.00"") & ""   SALDO: "" & Format([SALDO_PREVENTIVO],""#,##0.00"")", 0, 0.65, 18.9, 0.5
        Else
            Testo r, SezP(k), "=""Saldo iniziale: "" & Format([SALDO_INIZIALE],""#,##0.00"") & ""   Versato: "" & Format([VERSATO],""#,##0.00"") & " & _
                  """   SALDO FINALE (+ debito / - credito): "" & Format([SALDO_CONSUNTIVO],""#,##0.00"")", 0, 0.65, 18.9, 0.5
        End If
        r.Controls(r.Controls.Count - 1).FontBold = True
        r.Section(SezP(k)).Height = cm(1.4)
        Totale r, acFooter, g, 5, "QUOTA", 0.2, "TOTALE RIPARTITO:"
        SalvaReport r, IIf(i = 1, "P05_MAST_TB12_Rpt_01_RIPARTO_PREVENTIVO", "P05_MAST_TB12_Rpt_02_RIPARTO_CONSUNTIVO")
    Next

    ' ---------- R06 GIORNALE ----------
    Passo "P05_MAST_TB10_Rpt_01_GIORNALE"
    Set r = NuovoReport("P05_MAST_TB10_QrySlc_02_MASTRO_STAMPA", "Giornale di cassa (cronologico)", True)
    Gruppo r, "DATA_MOV", False, False
    Gruppo r, "NRO_REG", False, False
    g = Array("DATA_MOV|Data|2.2|D", "NRO_REG|Reg.|1.1|N", "COD_CONTO|Conto|1.3|T", "CONTO|Descrizione conto|5.5|T", "DESCRIZIONE|Operazione|9.5|T", _
              "CONDOMINO|Condomino|3.4|T", "ENTRATA|Entrate|2.2|E", "USCITA|Uscite|2.2|E")
    Griglia r, g, 0, acPageHeader
    For i = 0 To 7
        r.Controls(Split(g(i), "|")(0)).FontSize = 8
    Next
    Totale r, acFooter, g, 6, "ENTRATA", 0.2, "TOTALI:"
    Totale r, acFooter, g, 7, "USCITA", 0.2
    Testo r, acFooter, "=""Saldo (entrate - uscite): "" & Format(Sum([ENTRATA])-Sum([USCITA]),""#,##0.00"")", 15, 0.8, 12.4, 0.5
    SalvaReport r, "P05_MAST_TB10_Rpt_01_GIORNALE"

    ' ---------- R07 MASTRO PER CONTO ----------
    Passo "P05_MAST_TB10_Rpt_02_MASTRO"
    Set r = NuovoReport("P05_MAST_TB10_QrySlc_02_MASTRO_STAMPA", "Mastro per conto", True)
    k = Gruppo(r, "NRO_ORD", True, True)
    Gruppo r, "DATA_MOV", False, False
    Gruppo r, "NRO_REG", False, False
    Set c = Testo(r, SezT(k), "=[COD_CONTO] & "" - "" & [CONTO] & ""   ("" & [GRUPPO] & "")""", 0, 0.1, 20, 0.55)
    c.FontBold = True: c.ForeColor = C_BLU
    g = Array("DATA_MOV|Data|2.2|D", "NRO_REG|Reg.|1.1|N", "DESCRIZIONE|Operazione|13|T", "CONDOMINO|Condomino|4.5|T", "ENTRATA|Entrate|2.6|E", "USCITA|Uscite|2.6|E")
    Griglia r, g, 0, acPageHeader
    Totale r, SezP(k), g, 4, "ENTRATA", 0.05, "Totale conto:"
    Totale r, SezP(k), g, 5, "USCITA", 0.05
    Totale r, acFooter, g, 4, "ENTRATA", 0.2, "TOTALI GENERALI:"
    Totale r, acFooter, g, 5, "USCITA", 0.2
    SalvaReport r, "P05_MAST_TB10_Rpt_02_MASTRO"

    ' ---------- R08 CONSUNTIVO ----------
    Passo "P05_MAST_TB08_Rpt_01_CONSUNTIVO"
    Set r = NuovoReport("P05_MAST_TB08_QrySlc_04_CONSUNTIVO_CONTI", "Consuntivo: preventivo / mastro per conto", True)
    k = Gruppo(r, "GRUPPO", True, True)
    Gruppo r, "NRO_ORD", False, False
    Set c = Testo(r, SezT(k), "GRUPPO", 0, 0.1, 15, 0.55): c.FontBold = True: c.ForeColor = C_BLU
    g = Array("COD_CONTO|Conto|1.4|T", "DESCRIZIONE|Descrizione|7.5|T", "TIPO_CONTO|T|0.6|T", "COD_TAB|Tabella|1.8|T", "PREVENTIVO|Preventivo|2.8|E", _
              "ENTRATE|Entrate|2.8|E", "USCITE|Uscite|2.8|E", "CONSUNTIVO|Consuntivo|2.8|E", "SCOSTAMENTO|Scostamento|2.8|E")
    Griglia r, g, 0, acPageHeader
    For i = 4 To 8
        Totale r, SezP(k), g, i, Split(g(i), "|")(0), 0.05, IIf(i = 4, "Totale gruppo:", "")
        Totale r, acFooter, g, i, Split(g(i), "|")(0), 0.2, IIf(i = 4, "TOTALI:", "")
    Next
    Testo r, acFooter, "=""Saldo di cassa a fine esercizio (entrate - uscite): "" & Format(Sum([ENTRATE])-Sum([USCITE]),""#,##0.00"")", 10, 0.85, 17.5, 0.5
    r.Controls(r.Controls.Count - 1).FontBold = True
    SalvaReport r, "P05_MAST_TB08_Rpt_01_CONSUNTIVO"

    ' ---------- R10 SITUAZIONE CONDOMINI ----------
    Passo "P05_MAST_TB11_Rpt_01_SITUAZIONE"
    Set r = NuovoReport("P05_MAST_TB11_QrySlc_01_SITUAZIONE", "Situazione condomini (saldo positivo = debito)", True)
    Gruppo r, "DENOMINAZIONE", False, False
    g = Array("DENOMINAZIONE|Condomino|7|T", "SALDO_INIZIALE|Saldo iniziale|2.6|E", "QUOTA_PREVENTIVO|Quota prev.|2.6|E", "RATA|Rata|2.3|E", _
              "QUOTA_CONSUNTIVO|Quota cons.|2.6|E", "VERSATO|Versato|2.6|E", "SALDO_PREVENTIVO|Saldo su prev.|2.8|E", "SALDO_CONSUNTIVO|Saldo su cons.|2.8|E")
    Griglia r, g, 0, acPageHeader
    For i = 1 To 7
        Totale r, acFooter, g, i, Split(g(i), "|")(0), 0.2, IIf(i = 1, "TOTALI:", "")
    Next
    SalvaReport r, "P05_MAST_TB11_Rpt_01_SITUAZIONE"

    L "Report creati"
End Sub

' =====================================================================
' ---------------------------------------------------------------------
' Description di ogni oggetto P05_MAST_ (97_REGOLE\NOMI.md, sezione 5): nome esteso e tabella
' su cui lavora, ricavati dal nome; cosi' si rigenera insieme agli oggetti.
Private Sub Descrizioni()
    Dim db As DAO.Database, td As DAO.TableDef, qd As DAO.QueryDef, c As Variant, d As DAO.Document
    Set db = CurrentDb
    For Each td In db.TableDefs
        If td.Name Like "P05_MAST_TB##_*" Then
            ImpostaDescr td, "Tabella " & Replace(Mid(td.Name, 15), "_", " ") & _
                IIf(Len(td.Connect) > 0, " del MASTER condominio (collegata al back-end " & BE_NOME & ")", " del MASTER condominio (locale del front-end)")
        End If
    Next
    For Each qd In db.QueryDefs
        If qd.Name Like "P05_MAST_TB##_*" Then ImpostaDescr qd, DescrServizio(qd.Name)
    Next
    For Each c In Array("Forms", "Reports", "Modules")
        For Each d In db.Containers(c).Documents
            If d.Name Like "P05_MAST_TB##_*" Then ImpostaDescr d, DescrServizio(d.Name)
        Next
    Next
    L "Descrizioni impostate"
End Sub

' P05_MAST_TB<NN>_<TIPO>_<NN>_<NOME> -> "Maschera NOME, lavora sui dati di P05_MAST_TB<NN>_..."
Private Function DescrServizio(ByVal n As String) As String
    Dim p() As String, tipo As String, nome As String, tb As String, i As Integer
    p = Split(n, "_")
    Select Case p(3)
        Case "QrySlc": tipo = "Query di selezione"
        Case "QryUpd": tipo = "Query di aggiornamento"
        Case "QryIns": tipo = "Query di accodamento"
        Case "QryDlt": tipo = "Query di eliminazione"
        Case "Frm": tipo = "Maschera"
        Case "Rpt": tipo = "Report"
        Case "Mdl": tipo = "Modulo VBA"
        Case Else: tipo = p(3)
    End Select
    For i = 5 To UBound(p): nome = nome & IIf(Len(nome) > 0, " ", "") & p(i): Next
    tb = TabellaDi(p(2))
    DescrServizio = tipo & " " & nome & " del MASTER condominio" & _
        IIf(Len(tb) > 0, ", lavora sui dati di " & tb, ", non legato a una tabella")
End Function

' Nome della tabella con il numero TB<NN> (vuoto per TB00, oggetti non legati a una tabella)
Private Function TabellaDi(ByVal tbnn As String) As String
    Dim td As DAO.TableDef
    If tbnn = "TB00" Then Exit Function
    For Each td In CurrentDb.TableDefs
        If td.Name Like "P05_MAST_" & tbnn & "_*" Then TabellaDi = td.Name: Exit Function
    Next
End Function

' Imposta la proprieta' Description, creandola se non c'e' ancora
Private Sub ImpostaDescr(o As Object, ByVal testo As String)
    On Error Resume Next
    o.Properties("Description") = testo
    If Err.Number <> 0 Then
        Err.Clear
        o.Properties.Append o.CreateProperty("Description", dbText, testo)
    End If
    On Error GoTo 0
End Sub

Private Sub ImpostaAvvio()
    ImpostaProp "StartupForm", dbText, "P05_MAST_TB00_Frm_01_MENU"
    ImpostaProp "AppTitle", dbText, "MASTER - Gestione Condomini"
    ImpostaProp "StartupShowDBWindow", dbBoolean, True
    Application.RefreshTitleBar
    L "Avvio impostato"
End Sub

Private Sub ImpostaProp(ByVal nome As String, ByVal tipo As Integer, ByVal valore As Variant)
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    db.Properties(nome) = valore
    If Err.Number = 3270 Then
        Err.Clear
        db.Properties.Append db.CreateProperty(nome, tipo, valore)
    End If
End Sub
