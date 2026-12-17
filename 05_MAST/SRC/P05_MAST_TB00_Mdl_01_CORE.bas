Option Compare Database
Option Explicit
' =====================================================================
'  P05_MAST_TB00_Mdl_01_CORE  -  MASTER Gestione Condomini (multicondominio/multianno)
'  Parametri di lavoro, avvio, riparti, attivazione e chiusura esercizio
' =====================================================================

Private mCond As Long
Private mEser As Long
Private mSogg As Long
Private mTipoRip As String

Public Const BE_NOME As String = "05_MAST_DATI.accdb"

' ---------------------------------------------------------------------
'  PARAMETRI CORRENTI (condominio / esercizio / soggetto)
' ---------------------------------------------------------------------
Public Function fCond() As Long
    If mCond = 0 Then CaricaParametri
    fCond = mCond
End Function

Public Function fEser() As Long
    If mEser = 0 Then CaricaParametri
    fEser = mEser
End Function

Public Function fSogg() As Long
    fSogg = mSogg
End Function

Public Function fTipoRip() As String
    If mTipoRip = "" Then mTipoRip = "P"
    fTipoRip = mTipoRip
End Function

Public Sub ImpostaTipoRip(ByVal t As String)
    mTipoRip = t
End Sub

Public Sub ImpostaSogg(ByVal id As Long)
    mSogg = id
End Sub

Private Sub CaricaParametri()
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset("SELECT ID_COND, ID_ESER FROM P05_MAST_TB13_PARAMETRI WHERE ID=1")
    If Not rs.EOF Then
        mCond = Nz(rs!ID_COND, 0)
        mEser = Nz(rs!ID_ESER, 0)
    End If
    rs.Close
    If mCond = 0 Then mCond = Nz(DMin("ID_COND", "P05_MAST_TB01_CONDOMINI"), 0)
    If mEser = 0 And mCond <> 0 Then mEser = Nz(DMax("ID_ESER", "P05_MAST_TB02_ESERCIZI", "ID_COND=" & mCond), 0)
End Sub

Public Sub ImpostaParametri(ByVal idCond As Long, ByVal idEser As Long)
    ' esercizio piu recente del condominio se quello indicato manca o non appartiene al condominio
    If Nz(DLookup("ID_COND", "P05_MAST_TB02_ESERCIZI", "ID_ESER=" & idEser), 0) <> idCond Then
        idEser = Nz(DMax("ID_ESER", "P05_MAST_TB02_ESERCIZI", "ID_COND=" & idCond & " AND ANNO=" & _
                 Nz(DMax("ANNO", "P05_MAST_TB02_ESERCIZI", "ID_COND=" & idCond), 0)), 0)
    End If
    mCond = idCond: mEser = idEser
    CurrentDb.Execute "UPDATE P05_MAST_TB13_PARAMETRI SET ID_COND=" & mCond & ", ID_ESER=" & mEser & " WHERE ID=1", dbFailOnError
End Sub

Public Function fDataRif() As Date
    ' data di riferimento per titolari "attuali": oggi, limitata all'esercizio corrente (in cache)
    Static dRif As Date, eRif As Long
    Dim di As Variant, df As Variant
    If eRif <> fEser() Or dRif = 0 Then
        di = DLookup("DATA_INIZIO", "P05_MAST_TB02_ESERCIZI", "ID_ESER=" & fEser())
        df = DLookup("DATA_FINE", "P05_MAST_TB02_ESERCIZI", "ID_ESER=" & fEser())
        dRif = Date
        If Not IsNull(df) Then If dRif > df Then dRif = df
        If Not IsNull(di) Then If dRif < di Then dRif = di
        eRif = fEser()
    End If
    fDataRif = dRif
End Function

Public Function fConta(ByVal sql As String) As Long
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset(sql, dbOpenSnapshot)
    fConta = Nz(rs.Fields(0).Value, 0)
    rs.Close
End Function

Public Function fStatoEser() As String
    fStatoEser = Nz(DLookup("STATO", "P05_MAST_TB02_ESERCIZI", "ID_ESER=" & fEser()), "")
End Function

Public Function fDescrCorrente() As String
    Dim c As String, e As String
    c = Nz(DLookup("COD_COND & ' - ' & DENOMINAZIONE", "P05_MAST_TB01_CONDOMINI", "ID_COND=" & fCond()), "(nessun condominio)")
    e = Nz(DLookup("'Esercizio ' & ANNO & '  [' & STATO & ']  dal ' & Format(DATA_INIZIO,'dd/mm/yyyy') & ' al ' & Format(DATA_FINE,'dd/mm/yyyy')", _
                   "P05_MAST_TB02_ESERCIZI", "ID_ESER=" & fEser()), "(nessun esercizio)")
    fDescrCorrente = c & "   |   " & e
End Function

Public Function fTitolari(ByVal idUnita As Variant, Optional ByVal soloAttuali As Boolean = True) As String
    ' elenco dei proprietari dell'unita (alla data di riferimento)
    Dim rs As DAO.Recordset, s As String, w As String
    If IsNull(idUnita) Then Exit Function
    w = "t.ID_UNITA=" & idUnita & " AND t.RUOLO<>'CONDUTTORE'"
    If soloAttuali Then
        w = w & " AND (t.DATA_INGRESSO Is Null Or t.DATA_INGRESSO<=" & SqlData(fDataRif()) & ")" & _
                " AND (t.DATA_USCITA Is Null Or t.DATA_USCITA>=" & SqlData(fDataRif()) & ")"
    End If
    Set rs = CurrentDb.OpenRecordset("SELECT s.DENOMINAZIONE, t.QUOTA_PERC FROM P05_MAST_TB05_TITOLARITA AS t " & _
             "INNER JOIN P05_MAST_TB03_SOGGETTI AS s ON t.ID_SOGG=s.ID_SOGG WHERE " & w & " ORDER BY s.DENOMINAZIONE", dbOpenSnapshot)
    Do Until rs.EOF
        s = s & IIf(s = "", "", "; ") & rs!DENOMINAZIONE & IIf(Nz(rs!QUOTA_PERC, 100) <> 100, " (" & rs!QUOTA_PERC & "%)", "")
        rs.MoveNext
    Loop
    rs.Close
    fTitolari = s
End Function

Public Function SqlData(ByVal d As Variant) As String
    If IsNull(d) Then SqlData = "Null" Else SqlData = Format(d, "\#mm\/dd\/yyyy\#")
End Function

' ---------------------------------------------------------------------
'  AVVIO: ricollega il back-end nella stessa cartella del front-end
' ---------------------------------------------------------------------
Public Function Avvio() As Boolean
    On Error GoTo ERR_
    Dim db As DAO.Database, td As DAO.TableDef, be As String, n As Long
    be = CurrentProject.Path & "\" & BE_NOME
    Set db = CurrentDb
    For Each td In db.TableDefs
        If Len(td.Connect) > 0 Then
            If InStr(1, td.Connect, ";DATABASE=" & be, vbTextCompare) = 0 Then
                td.Connect = ";DATABASE=" & be
                td.RefreshLink
                n = n + 1
            End If
        End If
    Next
    If n > 0 Then Debug.Print "Ricollegate " & n & " tabelle a " & be
    mCond = 0: mEser = 0
    CaricaParametri
    Avvio = True
    Exit Function
ERR_:
    MsgBox "Impossibile collegare il database dati:" & vbCrLf & be & vbCrLf & vbCrLf & Err.Description, vbCritical, "MASTER"
End Function

' ---------------------------------------------------------------------
'  NAVIGAZIONE
' ---------------------------------------------------------------------
Public Function ApriForm(ByVal nome As String, Optional ByVal tipoRip As String = "") As Boolean
    If tipoRip <> "" Then
        mTipoRip = tipoRip
        If CurrentProject.AllForms(nome).IsLoaded Then DoCmd.Close acForm, nome
    End If
    DoCmd.OpenForm nome
End Function

Public Function ApriReport(ByVal nome As String, Optional ByVal tipoRip As String = "") As Boolean
    If tipoRip <> "" Then
        mTipoRip = tipoRip
        If CurrentProject.AllReports(nome).IsLoaded Then DoCmd.Close acReport, nome
    End If
    DoCmd.OpenReport nome, acViewPreview
End Function

Public Function ChiudiForm() As Boolean
    DoCmd.Close acForm, Screen.ActiveForm.Name
End Function

Public Function RiaggiornaTutto() As Boolean
    ' riaggiorna tutte le maschere aperte dopo un cambio di parametri
    Dim i As Integer
    For i = Forms.Count - 1 To 0 Step -1
        RiaggiornaForm Forms(i)
    Next
End Function

Public Sub RiaggiornaForm(frm As Form)
    On Error Resume Next
    Dim c As Control, so As String
    If frm.RecordSource <> "" Then frm.Requery
    For Each c In frm.Controls
        Select Case c.ControlType
            Case acSubform
                so = c.SourceObject
                If Left(so, 6) = "Query." Then
                    c.SourceObject = so          ' rilegge le colonne dei campi incrociati
                Else
                    c.Requery
                End If
            Case acComboBox, acListBox: c.Requery
            Case acTextBox: If Left(c.ControlSource, 1) = "=" Then c.Requery
        End Select
    Next
    If frm.Tag <> "" Then ProteggiForm frm.Name
End Sub

' --- menu principale ---
Public Function MenuApri() As Boolean
    Dim f As Form
    Set f = Forms("P05_MAST_TB00_Frm_01_MENU")
    f!cboCond = fCond()
    f!cboEser.Requery
    f!cboEser = fEser()
    f!txtCorrente.Requery
End Function

Public Function MenuCambiaCond() As Boolean
    Dim f As Form
    Set f = Forms("P05_MAST_TB00_Frm_01_MENU")
    If IsNull(f!cboCond) Then Exit Function
    ImpostaParametri f!cboCond, 0
    f!cboEser.Requery
    f!cboEser = fEser()
    f!txtCorrente.Requery
    RiaggiornaAltre "P05_MAST_TB00_Frm_01_MENU"
End Function

Public Function MenuCambiaEser() As Boolean
    Dim f As Form
    Set f = Forms("P05_MAST_TB00_Frm_01_MENU")
    If IsNull(f!cboEser) Then Exit Function
    ImpostaParametri fCond(), f!cboEser
    f!txtCorrente.Requery
    RiaggiornaAltre "P05_MAST_TB00_Frm_01_MENU"
End Function

Private Sub RiaggiornaAltre(ByVal escludi As String)
    Dim i As Integer
    For i = Forms.Count - 1 To 0 Step -1
        If Forms(i).Name <> escludi Then RiaggiornaForm Forms(i)
    Next
End Sub

' --- ricerca record da combo "cboCerca" ---
Public Function CercaRecord(ByVal campo As String) As Boolean
    Dim f As Form
    Set f = Screen.ActiveForm
    If IsNull(f!cboCerca) Then Exit Function
    f.Recordset.FindFirst "[" & campo & "]=" & f!cboCerca
    f!cboCerca = Null
End Function

' --- scheda proprietario ---
Public Function SchedaCurrent() As Boolean
    On Error Resume Next
    Dim f As Form, c As Control
    Set f = Forms("P05_MAST_TB03_Frm_02_SCHEDA_PROPRIETARIO")
    mSogg = Nz(f!ID_SOGG, 0)
    For Each c In f.Controls
        If c.ControlType = acSubform Then
            If Left(c.SourceObject, 6) = "Query." Then c.SourceObject = c.SourceObject Else c.Requery
        End If
    Next
End Function

' --- blocca le modifiche se lo stato dell'esercizio non e' tra quelli indicati nel Tag della maschera ---
Public Function ProteggiForm(ByVal nomeForm As String) As Boolean
    Dim f As Form, ok As Boolean, statoAmmesso As String
    Set f = Forms(nomeForm)
    statoAmmesso = f.Tag
    ok = (InStr(1, statoAmmesso, fStatoEser()) > 0 And fStatoEser() <> "")
    f.AllowAdditions = ok: f.AllowEdits = ok: f.AllowDeletions = ok
    On Error Resume Next
    f!lblStato.Caption = IIf(ok, "Modificabile (esercizio " & fStatoEser() & ")", _
                         "SOLA LETTURA: esercizio " & fStatoEser() & " (modificabile se " & statoAmmesso & ")")
End Function

Public Function FiltraMastro() As Boolean
    Dim f As Form
    Set f = Screen.ActiveForm
    If IsNull(f!cboFiltroConto) Then
        f.FilterOn = False
    Else
        f.Filter = "ID_CONTO=" & f!cboFiltroConto
        f.FilterOn = True
    End If
End Function

' ---------------------------------------------------------------------
'  RIPARTO (P = preventivo, C = consuntivo)
' ---------------------------------------------------------------------
Public Function CalcolaRiparto(ByVal tipo As String, Optional ByVal silenzioso As Boolean = False) As Boolean
    On Error GoTo ERR_
    Dim db As DAO.Database, e As Long, sqlTot As String, msg As String
    Dim totRip As Currency, totCalc As Currency, nNoTab As Long, nNoProp As Long
    e = fEser()
    If e = 0 Then MsgBox "Selezionare un esercizio.", vbExclamation: Exit Function
    Set db = CurrentDb

    If tipo = "P" Then
        sqlTot = "SELECT c.ID_CONTO, c.ID_TAB, Sum(p.IMPORTO) AS TOT FROM P05_MAST_TB08_PIANO_CONTI AS c " & _
                 "INNER JOIN P05_MAST_TB09_PREVENTIVO AS p ON c.ID_CONTO=p.ID_CONTO " & _
                 "WHERE c.ID_ESER=" & e & " AND c.TIPO_CONTO='U' AND c.ID_TAB Is Not Null GROUP BY c.ID_CONTO, c.ID_TAB"
    Else
        sqlTot = "SELECT c.ID_CONTO, c.ID_TAB, Sum(Nz(m.USCITA,0))-Sum(Nz(m.ENTRATA,0)) AS TOT FROM P05_MAST_TB08_PIANO_CONTI AS c " & _
                 "INNER JOIN P05_MAST_TB10_MASTRO AS m ON c.ID_CONTO=m.ID_CONTO " & _
                 "WHERE c.ID_ESER=" & e & " AND c.TIPO_CONTO='U' AND c.ID_TAB Is Not Null GROUP BY c.ID_CONTO, c.ID_TAB"
    End If

    db.Execute "DELETE FROM P05_MAST_TB12_RIPARTO WHERE ID_ESER=" & e & " AND TIPO_RIP='" & tipo & "'", dbFailOnError
    db.Execute "INSERT INTO P05_MAST_TB12_RIPARTO (ID_ESER, TIPO_RIP, ID_CONTO, ID_TAB, ID_UNITA, ID_SOGG, MILLESIMI, FRAZ_POSSESSO, IMPORTO_CONTO, QUOTA, DATA_CALCOLO) " & _
        "SELECT " & e & ", '" & tipo & "', k.ID_CONTO, k.ID_TAB, m.ID_UNITA, b.ID_SOGG, m.MILLESIMI, b.FRAZ, k.TOT, " & _
        "CCur(Round(k.TOT*m.MILLESIMI/tt.TOT_MILL*b.FRAZ,2)), Now() " & _
        "FROM ((( " & sqlTot & " ) AS k INNER JOIN P05_MAST_TB07_MILLESIMI AS m ON k.ID_TAB=m.ID_TAB) " & _
        "INNER JOIN (SELECT ID_TAB, Sum(MILLESIMI) AS TOT_MILL FROM P05_MAST_TB07_MILLESIMI GROUP BY ID_TAB) AS tt ON m.ID_TAB=tt.ID_TAB) " & _
        "INNER JOIN P05_MAST_TB05_QrySlc_02_PROPR_PERIODO AS b ON m.ID_UNITA=b.ID_UNITA " & _
        "WHERE tt.TOT_MILL<>0 AND m.MILLESIMI<>0", dbFailOnError

    ' controlli di quadratura
    totRip = Nz(DSum("QUOTA", "P05_MAST_TB12_RIPARTO", "ID_ESER=" & e & " AND TIPO_RIP='" & tipo & "'"), 0)
    If tipo = "P" Then
        totCalc = Nz(DSum("IMPORTO", "P05_MAST_TB09_QrySlc_01_PREVENTIVO", "TIPO_CONTO='U'"), 0)
        nNoTab = DCount("*", "P05_MAST_TB09_QrySlc_01_PREVENTIVO", "TIPO_CONTO='U' AND ID_TAB Is Null")
    Else
        totCalc = Nz(DSum("CONSUNTIVO", "P05_MAST_TB08_QrySlc_04_CONSUNTIVO_CONTI", "TIPO_CONTO='U'"), 0)
        nNoTab = DCount("*", "P05_MAST_TB08_QrySlc_04_CONSUNTIVO_CONTI", "TIPO_CONTO='U' AND ID_TAB Is Null AND Nz(CONSUNTIVO,0)<>0")
    End If
    nNoProp = DCount("*", "P05_MAST_TB07_QrySlc_02_UNITA_SENZA_PROPR", "MILL_TOTALI<>0")

    msg = "Riparto " & IIf(tipo = "P", "PREVENTIVO", "CONSUNTIVO") & " calcolato." & vbCrLf & vbCrLf & _
          "Totale spese da ripartire:  " & Format(totCalc, "#,##0.00") & vbCrLf & _
          "Totale ripartito ai condomini:  " & Format(totRip, "#,##0.00") & vbCrLf & _
          "Differenza:  " & Format(totCalc - totRip, "#,##0.00")
    If nNoTab > 0 Then msg = msg & vbCrLf & vbCrLf & "ATTENZIONE: " & nNoTab & " righe/conti di spesa senza tabella millesimale (non ripartiti)."
    If nNoProp > 0 Then msg = msg & vbCrLf & "ATTENZIONE: " & nNoProp & " unita con millesimi ma senza proprietario nel periodo."
    If Abs(totCalc - totRip) >= 1 Then msg = msg & vbCrLf & "Verificare le tabelle millesimali vuote o i titolari mancanti (Controllo quadrature)."
    If Not silenzioso Then MsgBox msg, IIf(Abs(totCalc - totRip) < 1, vbInformation, vbExclamation), "MASTER - Riparto"
    RiaggiornaTutto
    CalcolaRiparto = True
    Exit Function
ERR_:
    MsgBox "Errore nel calcolo del riparto: " & Err.Description, vbCritical, "MASTER"
End Function

Public Function CalcolaRipartoPrev() As Boolean
    CalcolaRipartoPrev = CalcolaRiparto("P")
End Function

Public Function CalcolaRipartoCons() As Boolean
    CalcolaRipartoCons = CalcolaRiparto("C")
End Function

' ---------------------------------------------------------------------
'  CICLO DI VITA DELL'ESERCIZIO
'   PREVENTIVO --(approva/attiva)--> ATTIVO (mastro) --(chiudi)--> CHIUSO
' ---------------------------------------------------------------------
Public Function AttivaEsercizio() As Boolean
    Dim e As Long
    e = fEser()
    If fStatoEser() <> "PREVENTIVO" Then
        MsgBox "L'esercizio e' gia' " & fStatoEser() & ".", vbInformation, "MASTER": Exit Function
    End If
    If Nz(DSum("IMPORTO", "P05_MAST_TB09_QrySlc_01_PREVENTIVO"), 0) = 0 Then
        If MsgBox("Il preventivo e' vuoto. Attivare comunque l'esercizio?", vbQuestion + vbYesNo, "MASTER") = vbNo Then Exit Function
    ElseIf MsgBox("Approvare il preventivo e attivare l'esercizio?" & vbCrLf & vbCrLf & _
                  "Verra' calcolato il riparto preventivo e il mastro sara' aperto alle registrazioni.", _
                  vbQuestion + vbYesNo, "MASTER") = vbNo Then
        Exit Function
    End If
    If Not CalcolaRiparto("P", True) Then Exit Function
    CurrentDb.Execute "UPDATE P05_MAST_TB02_ESERCIZI SET STATO='ATTIVO', DATA_APPROV_PREV=Date() WHERE ID_ESER=" & e, dbFailOnError
    RiaggiornaTutto
    MsgBox "Esercizio attivato. Il mastro e' ora aperto alle registrazioni.", vbInformation, "MASTER"
    AttivaEsercizio = True
End Function

Public Function ChiudiEsercizio() As Boolean
    On Error GoTo ERR_
    Dim db As DAO.Database, e As Long, idCond As Long, anno As Integer, eNext As Long
    Dim di As Date, df As Date, nSaldi As Long
    e = fEser()
    If fStatoEser() <> "ATTIVO" Then
        MsgBox "Si puo' chiudere solo un esercizio ATTIVO (stato attuale: " & fStatoEser() & ").", vbExclamation, "MASTER": Exit Function
    End If
    idCond = DLookup("ID_COND", "P05_MAST_TB02_ESERCIZI", "ID_ESER=" & e)
    anno = DLookup("ANNO", "P05_MAST_TB02_ESERCIZI", "ID_ESER=" & e)
    If MsgBox("Chiudere l'esercizio " & anno & " con il consuntivo?" & vbCrLf & vbCrLf & _
              "1) calcolo del riparto consuntivo" & vbCrLf & _
              "2) creazione dell'esercizio " & anno + 1 & " (se manca) con copia del piano dei conti e del preventivo" & vbCrLf & _
              "3) riporto dei saldi finali dei condomini come saldi iniziali " & anno + 1 & " (sostituiscono quelli presenti)" & vbCrLf & _
              "4) esercizio " & anno & " in stato CHIUSO (sola lettura)", vbQuestion + vbYesNo, "MASTER - Chiusura") = vbNo Then Exit Function

    If Not CalcolaRiparto("C", True) Then Exit Function
    Set db = CurrentDb
    eNext = Nz(DLookup("ID_ESER", "P05_MAST_TB02_ESERCIZI", "ID_COND=" & idCond & " AND ANNO=" & anno + 1), 0)
    If eNext = 0 Then eNext = NuovoEsercizioDa(e)

    ' riporto saldi: saldo finale = saldo iniziale + quota consuntivo - versato
    db.Execute "DELETE FROM P05_MAST_TB11_SALDI_INIZIALI WHERE ID_ESER=" & eNext, dbFailOnError
    db.Execute "INSERT INTO P05_MAST_TB11_SALDI_INIZIALI (ID_ESER, ID_SOGG, SALDO, ANNOTAZIONI) " & _
               "SELECT " & eNext & ", ID_SOGG, SALDO_CONSUNTIVO, 'Saldo finale esercizio " & anno & "' " & _
               "FROM P05_MAST_TB11_QrySlc_01_SITUAZIONE WHERE Nz(SALDO_CONSUNTIVO,0)<>0", dbFailOnError
    nSaldi = db.RecordsAffected
    db.Execute "UPDATE P05_MAST_TB02_ESERCIZI SET STATO='CHIUSO', DATA_APPROV_CONS=Date() WHERE ID_ESER=" & e, dbFailOnError
    RiaggiornaTutto
    MsgBox "Esercizio " & anno & " chiuso." & vbCrLf & nSaldi & " saldi riportati sull'esercizio " & anno + 1 & ".", vbInformation, "MASTER"
    ChiudiEsercizio = True
    Exit Function
ERR_:
    MsgBox "Errore in chiusura: " & Err.Description, vbCritical, "MASTER"
End Function

Public Function RiapriEsercizio() As Boolean
    If fStatoEser() = "PREVENTIVO" Then MsgBox "Esercizio gia' in fase di preventivo.", vbInformation: Exit Function
    If MsgBox("Riportare l'esercizio dallo stato " & fStatoEser() & " allo stato precedente?" & vbCrLf & _
              "(CHIUSO -> ATTIVO, ATTIVO -> PREVENTIVO)", vbQuestion + vbYesNo, "MASTER") = vbNo Then Exit Function
    CurrentDb.Execute "UPDATE P05_MAST_TB02_ESERCIZI SET STATO=IIf(STATO='CHIUSO','ATTIVO','PREVENTIVO') WHERE ID_ESER=" & fEser(), dbFailOnError
    RiaggiornaTutto
    RiapriEsercizio = True
End Function

Public Function NuovoEsercizioDa(ByVal eSrc As Long) As Long
    ' crea l'esercizio successivo copiando piano dei conti e preventivo
    Dim db As DAO.Database, idCond As Long, anno As Integer, di As Date, df As Date, eNew As Long
    Set db = CurrentDb
    idCond = DLookup("ID_COND", "P05_MAST_TB02_ESERCIZI", "ID_ESER=" & eSrc)
    anno = DLookup("ANNO", "P05_MAST_TB02_ESERCIZI", "ID_ESER=" & eSrc) + 1
    di = DateAdd("yyyy", 1, DLookup("DATA_INIZIO", "P05_MAST_TB02_ESERCIZI", "ID_ESER=" & eSrc))
    df = DateAdd("yyyy", 1, DLookup("DATA_FINE", "P05_MAST_TB02_ESERCIZI", "ID_ESER=" & eSrc))
    db.Execute "INSERT INTO P05_MAST_TB02_ESERCIZI (ID_COND, ANNO, DESCRIZIONE, DATA_INIZIO, DATA_FINE, STATO, NRO_RATE) " & _
               "SELECT ID_COND, " & anno & ", 'Gestione " & anno & "', " & SqlData(di) & ", " & SqlData(df) & ", 'PREVENTIVO', NRO_RATE " & _
               "FROM P05_MAST_TB02_ESERCIZI WHERE ID_ESER=" & eSrc, dbFailOnError
    eNew = DLookup("ID_ESER", "P05_MAST_TB02_ESERCIZI", "ID_COND=" & idCond & " AND ANNO=" & anno)
    CopiaPianoConti eSrc, eNew, True
    NuovoEsercizioDa = eNew
End Function

Public Sub CopiaPianoConti(ByVal eSrc As Long, ByVal eDst As Long, ByVal conPreventivo As Boolean)
    ' copia i conti mancanti (per codice) e, se richiesto, le righe di preventivo
    Dim db As DAO.Database, condDst As Long
    Set db = CurrentDb
    condDst = DLookup("ID_COND", "P05_MAST_TB02_ESERCIZI", "ID_ESER=" & eDst)
    ' la tabella millesimale si rimappa per codice sul condominio di destinazione
    db.Execute "INSERT INTO P05_MAST_TB08_PIANO_CONTI (ID_ESER, COD_CONTO, DESCRIZIONE, TIPO_CONTO, GRUPPO, NRO_ORD, ID_TAB, ANNOTAZIONI) " & _
               "SELECT " & eDst & ", c.COD_CONTO, c.DESCRIZIONE, c.TIPO_CONTO, c.GRUPPO, c.NRO_ORD, " & _
               "(SELECT TOP 1 t2.ID_TAB FROM P05_MAST_TB06_TABELLE_MILL AS t2 WHERE t2.ID_COND=" & condDst & " AND t2.COD_TAB=t.COD_TAB), c.ANNOTAZIONI " & _
               "FROM P05_MAST_TB08_PIANO_CONTI AS c LEFT JOIN P05_MAST_TB06_TABELLE_MILL AS t ON c.ID_TAB=t.ID_TAB " & _
               "WHERE c.ID_ESER=" & eSrc & " AND c.COD_CONTO NOT IN (SELECT COD_CONTO FROM P05_MAST_TB08_PIANO_CONTI WHERE ID_ESER=" & eDst & ")", dbFailOnError
    If conPreventivo Then
        If fConta("SELECT Count(*) FROM P05_MAST_TB09_PREVENTIVO AS p INNER JOIN P05_MAST_TB08_PIANO_CONTI AS c ON p.ID_CONTO=c.ID_CONTO WHERE c.ID_ESER=" & eDst) = 0 Then
            db.Execute "INSERT INTO P05_MAST_TB09_PREVENTIVO (ID_CONTO, NRO_RIGA, DESCRIZIONE, IMPORTO, ANNOTAZIONI) " & _
                       "SELECT d.ID_CONTO, p.NRO_RIGA, p.DESCRIZIONE, p.IMPORTO, 'Copiato dal preventivo precedente' " & _
                       "FROM (P05_MAST_TB09_PREVENTIVO AS p INNER JOIN P05_MAST_TB08_PIANO_CONTI AS s ON p.ID_CONTO=s.ID_CONTO) " & _
                       "INNER JOIN P05_MAST_TB08_PIANO_CONTI AS d ON s.COD_CONTO=d.COD_CONTO " & _
                       "WHERE s.ID_ESER=" & eSrc & " AND d.ID_ESER=" & eDst, dbFailOnError
        End If
    End If
End Sub

Public Function CopiaPianoDaPrecedente() As Boolean
    ' dal form Piano dei conti: copia dall'esercizio precedente (stesso condominio) o da un altro esercizio scelto
    Dim e As Long, eSrc As Variant, risp As String
    e = fEser()
    eSrc = DMax("ID_ESER", "P05_MAST_TB02_ESERCIZI", "ID_COND=" & fCond() & " AND ANNO<" & Nz(DLookup("ANNO", "P05_MAST_TB02_ESERCIZI", "ID_ESER=" & e), 0) & _
                " AND ID_ESER IN (SELECT ID_ESER FROM P05_MAST_TB08_PIANO_CONTI)")
    risp = InputBox("ID esercizio da cui copiare il piano dei conti" & vbCrLf & _
                    "(proposto l'esercizio precedente con piano dei conti; puo' essere anche di un altro condominio):", _
                    "Copia piano dei conti", Nz(eSrc, ""))
    If risp = "" Then Exit Function
    If Not IsNumeric(risp) Then Exit Function
    If DCount("*", "P05_MAST_TB02_ESERCIZI", "ID_ESER=" & CLng(risp)) = 0 Then MsgBox "Esercizio inesistente.", vbExclamation: Exit Function
    CopiaPianoConti CLng(risp), e, (MsgBox("Copiare anche le righe di preventivo?", vbQuestion + vbYesNo, "MASTER") = vbYes)
    RiaggiornaTutto
    MsgBox "Copia completata.", vbInformation, "MASTER"
    CopiaPianoDaPrecedente = True
End Function

Public Function NuovoEsercizio() As Boolean
    Dim e As Long
    If fEser() = 0 Then
        MsgBox "Creare il primo esercizio dalla maschera Condomini ed esercizi.", vbInformation: Exit Function
    End If
    Dim anno As Integer
    anno = Nz(DMax("ANNO", "P05_MAST_TB02_ESERCIZI", "ID_COND=" & fCond()), 0)
    If MsgBox("Creare l'esercizio " & anno + 1 & " copiando piano dei conti e preventivo dall'esercizio " & anno & "?", _
              vbQuestion + vbYesNo, "MASTER") = vbNo Then Exit Function
    e = NuovoEsercizioDa(DLookup("ID_ESER", "P05_MAST_TB02_ESERCIZI", "ID_COND=" & fCond() & " AND ANNO=" & anno))
    ImpostaParametri fCond(), e
    If CurrentProject.AllForms("P05_MAST_TB00_Frm_01_MENU").IsLoaded Then MenuApri
    RiaggiornaTutto
    NuovoEsercizio = True
End Function
