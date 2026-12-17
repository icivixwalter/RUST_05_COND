Option Compare Database
Option Explicit
' Collaudo automatico (modulo temporaneo, non incluso nel front-end finale)

Private Sub T(ByVal s As String)
    Dim n As Integer
    n = FreeFile
    Open CurrentProject.Path & "\..\..\LOG\MAST\test.log" For Append As #n
    Print #n, s
    Close #n
End Sub

Public Function TestTutto() As String
    Dim o As AccessObject, e As Long, cond As Long, q As Variant, rs As DAO.Recordset, nome As String
    On Error GoTo ERR_
    DoCmd.SetWarnings False
    Avvio
    cond = DLookup("ID_COND", "P05_MAST_TB01_CONDOMINI", "COD_COND='LETORRI'")

    ' ---- esercizio 2023: riparto preventivo ----
    e = DLookup("ID_ESER", "P05_MAST_TB02_ESERCIZI", "ID_COND=" & cond & " AND ANNO=2023")
    ImpostaParametri cond, e
    T "== LETORRI 2023 (" & fStatoEser() & ")"
    nome = "CalcolaRiparto P": CalcolaRiparto "P", True
    T "Preventivo totale: " & DSum("IMPORTO", "P05_MAST_TB09_QrySlc_01_PREVENTIVO") & "  ripartito: " & DSum("QUOTA", "P05_MAST_TB12_RIPARTO", "ID_ESER=" & e & " AND TIPO_RIP='P'")
    T "Righe riparto P: " & DCount("*", "P05_MAST_TB12_RIPARTO", "ID_ESER=" & e)
    For Each q In Array("P05_MAST_TB05_QrySlc_06_MILL_XTAB", "P05_MAST_TB04_QrySlc_04_MILL_UNITA_XTAB", "P05_MAST_TB06_QrySlc_03_QUADRATURA_TAB", "P05_MAST_TB07_QrySlc_02_UNITA_SENZA_PROPR", "P05_MAST_TB09_QrySlc_03_PREV_TOT_TAB", _
                        "P05_MAST_TB12_QrySlc_06_RIP_XTAB", "P05_MAST_TB12_QrySlc_03_RIP_QUADRATURA", "P05_MAST_TB11_QrySlc_01_SITUAZIONE", "P05_MAST_TB08_QrySlc_04_CONSUNTIVO_CONTI", "P05_MAST_TB05_QrySlc_05_MILL_SOGG_TAB", "P05_MAST_TB12_QrySlc_05_RIP_SOGG_CONTO", "P05_MAST_TB03_QrySlc_04_ANAGRAFICA_STAMPA", "P05_MAST_TB06_QrySlc_04_TABELLE_STAMPA", "P05_MAST_TB12_QrySlc_09_RIP_P_STAMPA")
        nome = "query " & q
        Set rs = CurrentDb.OpenRecordset(q, dbOpenSnapshot)
        If Not rs.EOF Then rs.MoveLast
        T "  " & q & ": " & rs.RecordCount & " righe, " & rs.Fields.Count & " colonne"
        rs.Close
    Next
    Set rs = CurrentDb.OpenRecordset("P05_MAST_TB06_QrySlc_03_QUADRATURA_TAB", dbOpenSnapshot)
    Do Until rs.EOF
        T "    " & rs!COD_TAB & " unita " & rs!NR_UNITA & " tot " & rs!TOT_MILLESIMI & " " & rs!ESITO
        rs.MoveNext
    Loop
    rs.Close
    Set rs = CurrentDb.OpenRecordset("SELECT TOP 5 * FROM P05_MAST_TB11_QrySlc_01_SITUAZIONE ORDER BY QUOTA_PREVENTIVO DESC", dbOpenSnapshot)
    Do Until rs.EOF
        T "    " & rs!DENOMINAZIONE & " saldo_ini " & rs!SALDO_INIZIALE & " prev " & rs!QUOTA_PREVENTIVO & " rata " & rs!RATA
        rs.MoveNext
    Loop
    rs.Close

    ' ---- esercizio 2022: riparto consuntivo ----
    e = DLookup("ID_ESER", "P05_MAST_TB02_ESERCIZI", "ID_COND=" & cond & " AND ANNO=2022")
    ImpostaParametri cond, e
    T "== LETORRI 2022 (" & fStatoEser() & ")"
    nome = "CalcolaRiparto C": CalcolaRiparto "C", True
    T "Consuntivo spese: " & DSum("CONSUNTIVO", "P05_MAST_TB08_QrySlc_04_CONSUNTIVO_CONTI", "TIPO_CONTO='U'") & "  ripartito: " & DSum("QUOTA", "P05_MAST_TB12_RIPARTO", "ID_ESER=" & e & " AND TIPO_RIP='C'")
    T "Entrate: " & DSum("ENTRATE", "P05_MAST_TB08_QrySlc_04_CONSUNTIVO_CONTI") & "  Uscite: " & DSum("USCITE", "P05_MAST_TB08_QrySlc_04_CONSUNTIVO_CONTI")
    T "Versamenti con condomino: " & DCount("*", "P05_MAST_TB10_QrySlc_04_VERSAMENTI") & " tot " & DSum("NETTO", "P05_MAST_TB10_QrySlc_04_VERSAMENTI")

    ' ---- apertura maschere ----
    ImpostaParametri cond, DLookup("ID_ESER", "P05_MAST_TB02_ESERCIZI", "ID_COND=" & cond & " AND ANNO=2023")
    ImpostaTipoRip "P"
    ImpostaSogg Nz(DLookup("ID_SOGG", "P05_MAST_TB03_SOGGETTI", "COD_SOGG='EVET'"), 0)
    For Each o In CurrentProject.AllForms
        nome = "form " & o.Name
        DoCmd.OpenForm o.Name
        DoEvents
        T "  OK " & nome
        DoCmd.Close acForm, o.Name, acSaveNo
    Next
    For Each o In CurrentProject.AllReports
        nome = "report " & o.Name
        DoCmd.OpenReport o.Name, acViewPreview
        DoEvents
        T "  OK " & nome & " pagine=" & Reports(o.Name).Pages
        DoCmd.Close acReport, o.Name, acSaveNo
    Next
    DoCmd.SetWarnings True
    TestTutto = "OK"
    Exit Function
ERR_:
    T "ERRORE in " & nome & ": " & Err.Number & " " & Err.Description
    TestTutto = "ERRORE in " & nome & ": " & Err.Description
End Function
