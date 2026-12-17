ANAGRAFICA_ANALISI.MD

DATABASE
	Note
		il db dell'anagrafica

		TB10_ANAGR.mdb


TABELLE
	ANAGR_Tb01_C0NDOMINI
	LeTorri_Tb10_MILLESIMI_PREV_2023
		Note
			questa è una anagrafica provvisoria basata sui millesimi del preventivo 20203



	Tb01_ANAGR_2021_PAGLIUCA
		Note
			Anagrafica basata sul consuntivo dei millesimi del 2021



	ANAGR_TB04_PEC_EMAIL
		Note
			2023_08_17 = creata una nuova tabella che riguarda le email e le pec ancora da gestire.
				@email_(tabella email e @pec del condominio)



QUERY
	QUERY_PROPRIETA
				Nota
					Le query di proprieta sono quelle che inviduano prima IL PROPRIETARIO dopo LE PROPRIETA e di suiguito i LOCATARI.


	QUERY_CONVOCAZIONE
	
	ANAGR_QryTb01_}------------------------------------------------@
	ANAGR_QryTb01_07_}-----------------------------------------GROUP
	
	ANAGR_QryTb01_08_CONVOCAZIONE
		nota
			query perla convocazione

		schema
			
			SELECT 
				ANAGR_TB01_PROPRIETARI.CODPROPR_s, 
				ANAGR_TB01_PROPRIETARI.CODCOND_s, 
				ANAGR_TB01_PROPRIETARI.DENOMINAZIONE_s, 
				ANAGR_TB01_PROPRIETARI.CONVOC_PRES_b, 
				ANAGR_TB01_PROPRIETARI.CONVOC_DELEGA_s,
				ANAGR_TB01_PROPRIETARI.MILL_TOTALI_dbl,
				"chiavi" AS TxtKey, 
				ANAGR_TB01_PROPRIETARI.CONVOC_PRES_b AS KeyCONVOC_PRES_b

				
			FROM ANAGR_TB01_PROPRIETARI
			WITH OWNERACCESS OPTION;


	ANAGR_QryTb01_08_CONVOCAZIONE_02_RicercaSOGG
		Nota
			query di ricerca nominativi DEVE essere effettuata tra L'ANAGRAFICA
				@Query@Ricerca@Nominativi_(query di ricerca @anagrafica DEI NOMINATIVI)
		schema
		
			SELECT 
				ANAGR_TB01_PROPRIETARI.CODPROPR_s, 
				ANAGR_TB01_PROPRIETARI.CODCOND_s, 
				ANAGR_TB01_PROPRIETARI.DENOMINAZIONE_s, 
				ANAGR_TB01_PROPRIETARI.CONVOC_PRES_b, 
				ANAGR_TB01_PROPRIETARI.CONVOC_DELEGA_s, 
				ANAGR_TB01_PROPRIETARI.MILL_TOTALI_dbl, 
				"chiavi" AS TxtKey, CONVOC_PRES_b AS KeyCONVOC_PRES_b

			FROM 
				ANAGR_TB01_PROPRIETARI
			WHERE 
				(((ANAGR_TB01_PROPRIETARI.DENOMINAZIONE_s) Like "*" & [denominazione] & "*"))
			WITH OWNERACCESS OPTION;


		

	ANAGR_QryTb01_08_CONVOCAZIONE_01_TotaliMilles_PRES
		Nota
			totale millesimi presenti

		SCHEMA
			
			SELECT 
				ANAGR_QryTb01_08_CONVOCAZIONE.CODCOND_s, 
				ANAGR_QryTb01_08_CONVOCAZIONE.KeyCONVOC_PRES_b, 
				Sum(ANAGR_QryTb01_08_CONVOCAZIONE.MILL_TOTALI_dbl) AS SommaDiMILL_TOTALI_dbl

			FROM 
				ANAGR_QryTb01_08_CONVOCAZIONE

			GROUP BY 
				ANAGR_QryTb01_08_CONVOCAZIONE.CODCOND_s, 
				ANAGR_QryTb01_08_CONVOCAZIONE.KeyCONVOC_PRES_b

			HAVING 
				(((ANAGR_QryTb01_08_CONVOCAZIONE.KeyCONVOC_PRES_b)=True))
			WITH OWNERACCESS OPTION;

	ANAGR_QryTb01_08_CONVOCAZIONE_01_TotaliMilles_ASS
		Nota
			Totale millesimi assenti

		SCHEMA

			SELECT 
				ANAGR_QryTb01_08_CONVOCAZIONE.CODCOND_s, 
				ANAGR_QryTb01_08_CONVOCAZIONE.KeyCONVOC_PRES_b, 
				Sum(ANAGR_QryTb01_08_CONVOCAZIONE.MILL_TOTALI_dbl) AS SommaDiMILL_TOTALI_dbl

			FROM 
				ANAGR_QryTb01_08_CONVOCAZIONE

			GROUP BY 
				ANAGR_QryTb01_08_CONVOCAZIONE.CODCOND_s, 
				ANAGR_QryTb01_08_CONVOCAZIONE.KeyCONVOC_PRES_b

			HAVING 
				(((ANAGR_QryTb01_08_CONVOCAZIONE.KeyCONVOC_PRES_b)=False))
			WITH OWNERACCESS OPTION;



FORM
	ANAGR_FrmTb01_M01_01_GEST_ANAGRAFICA
		Nota
			form master per la gestione anagrafica

		Pag_01 = ANAGRAFICA E CONVOCAZIONI
			ANAGR_FrmTb01_S01_CONDOMINI
				Nota
					sottoform relativa a tutti i condomini partecipanti al condominio

				dati
					Origine record = ANAGR_QryTb01_08_CONVOCAZIONE
						con questa query visualizzao i condomini partecipanti con i millesimi ed i calcoli
						per la presenza ed i millesimi
		Pag_02 = TOTALE MILL PRESENTI
			ANAGR_FrmTb01_S02_MILL_PRES
				Nota
					sottoform relativa ai millesimi presenti nella convocazione dell'assemblea

				Dati
					Origine record = ANAGR_QryTb01_08_CONVOCAZIONE_01_TotaliMilles_PRES
						con questa query vengono visualizzati tutti i presenti alla convocazione

		Pag_03 = TOTALE MILL ASSENTI
				Nota
					sottoform relativa alle votazioni

				Dati
					Origine record = ANAGR_QryTb01_08_CONVOCAZIONE_03_VOTAZIONI


		Pag_04 = TOTALI FAVOREVOLI
			ANAGR_FrmTb01_S04_VOTAZIONI=SI
				Nota
					sottoform di tutti i favorevoli

				Dati
					Origine record = ANAGR_QryTb01_08_CONVOCAZIONE_03_VOTAZIONI=SI
					
		Pag_05 = TOTALI I CONTRARI
			ANAGR_FrmTb01_S04_VOTAZIONI=NO
				Nota
					sottoform di tutti i contrari
				Dati
					Origine record = ANAGR_QryTb01_08_CONVOCAZIONE_03_VOTAZIONI=NO

					
		Pag_06 = TOTALI ASTENUTI
			ANAGR_FrmTb01_S04_VOTAZIONI=ASTENUTI
				Nota
					sottoform di tutti i contrari

				Dati
					Origine record = ANAGR_QryTb01_08_CONVOCAZIONE_03_VOTAZIONI=ASTENUTI



ATTIVITA
	CONVOCAZIONE_ASSEMBLEA
		Note
			Per la convocazione dell'assemblea vengono utilizzati i dati della
			tabella 
				ANAGR_TB01_PROPRIETARI
			i campi
				MILL_TOTALI_dbl = totali millesimi per ufficio
				CONVOC_PRES_s	= convocazione per l'assemblea  True =presente
								False = non presente





ACCESS
	TAB_CONTROLL

			Option Compare Database
			Option Explicit

			'//++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++//
			'//       LE VARIABILI DI MODULO
			'//
			'//++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++//


			'//LE VARIABILI DATABASE
			'//....................................................................//
			    
			    '//Database e Recordset di tipo DAO
			    'Dim DaoDB                                       As DAO.Database
			    'Dim DaoWks                                      As DAO.Workspace
			    'Dim DaoRs                                       As DAO.Recordset

			    '//Database e recordset di tipo ADO
			    'Dim ADODB                                       As Database
			    'Dim AdodaoRs                                    As Recordset
			    
			    
			    '//Stringa ssql e Path e per i Database ADO + DAO
			    Dim sSql                                        As String                       '//STRINGA SQL
			    Dim PATH_s                                      As String                       '//la path del database


			    '//Contatori
			    Dim icount                                      As Integer
			    Dim dbl_count                                   As Double
			    Dim NRO_CMD_i                                   As Integer                      '//Numero del comando
			    
			    'Le Variabili del Metodo TransferDatabase
			    
			    Dim Tipo_Trasferimento_s                        As String                       '//definire funzioni??...
			    Dim Tipo_Database_Dbase4_s                      As String                       '//...
			    Dim Tipo_Database_Paradox3_s                    As String
			    Dim SoloStruttura_b                             As Boolean
			    Dim NomeDabataseDb_s                            As String
			    Dim DbOrigine_s                                 As String
			    Dim DbDestinazione_s                            As String
			    Dim SalvaIdConnessione_b                        As Boolean

			'//....................................................................//


			'//LE VARIABILI DEI MESSAGGI
			'//....................................................................//

			    '//Variabili box messaggi                                                       '//MESSAGGI WINDOWS ACCESS
			    Dim MsgBox_Title_s                              As String                       '//TITOLO DEL MESSAGGIO da emettere
			    Dim MsgBox_s                                    As String                       '//messaggio del modulo da costruire
			    
			'//....................................................................//



			'//LE VARIABILI DEI MESSAGGI DI ERRORE DELLE ROUTINE O FUNZIONI -
			'//....................................................................//

			    '//Variabili box messaggi                                                       '//MESSAGGI DI ERRORE DELLE ROUTINE O LE FUNZIONI
			    Dim ROUT_NRO_i                                  As String                       '//Numero di routine/funzione
			    Dim ROUT_ERR_MSG_s                              As String                       '//messaggio di Errore della routine o funzione
			    Dim ROUT_NAME_MSG_s                             As String                       '//messaggio che identifica il nome della routine o funzione
			    
			'//....................................................................//




			'//LE VARIABILI GENERALI DELLA CLASSE FORM -
			'//....................................................................//

			 '//Variabili delle form e sotto form                                               '//LE VARIABILI PER LA GESTIONE DELLE FORM
			    Dim FormName_s                                  As String                       '//Nome della form
			    Dim SottFormName_s                              As String                       '//Nome della Sotto form collegata

			'....................................................................




			'//LE VARIABILI DI PROCEDURA DEI MODULI E DELLE FUNZIONI
			'//....................................................................//

			'//ERRORI PROCEDURA_FUNCTION O ROUTINE
			Dim ProceduraMessaggioErrore_s As String
			Dim ProceduraAttivaEseguita_s As String



			'//LE VARIABILI GENERICHE DI FUNZIONAMENTO
			'//....................................................................//

			    'Le variabili generiche
			    Dim Byte1 As Byte
			    Dim vV1 As Variant
			    Dim Dbl1 As Double
			    Dim Int1 As Integer
			    Dim Long1 As Long
			    Dim Bool1 As Boolean
			    Dim String1 As String


			'//....................................................................//

			'//++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++//
			'//       LE VARIABILI DI MODULO  *** fine ***
			'//
			'//++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++//


			'//****************************************************************************************************//
			'//         CIVILIA_FrmTb01_00_GE_ATTI
			'// SOTTO_FORM _
			        SottoForm_01 = CIVILIA_FrmTb01_01_ATTI _
			        SottoForm_02 = CIVILIA_FrmTb01_01_ATTI_FORMALI_TMP _
			        SottoForm_03 = CIVILIA_FrmTb01_01_ATTI_WORK_TMP _
			        SottoForm_04 = CIVILIA_FrmTb01_11_GRUPPO_ANNO _

			'// MODULI_NECESSARI+CLASSI _
			        CIVILIA_FrmTb01_00_GE_ATTI_Mdl_01_}----------------------------@ _
			        CIVILIA_FrmTb01_00_GE_ATTI_Mdl_01_MENU _

			'//QUERY_NECESSARIE_SOTTOFORM _
			    CIVILIA_QryTb01_01_ATTI _
			    CIVILIA_QryTb01_01_ATTI_FORMALI_TMP _
			    CIVILIA_QryTb01_01_ATTI_FORMALI_TMP _
			    CIVILIA_QryTb01_11_GRUPPO_ANNO _

			'//QUERY_DI_GESTIONE_NECESSARIE _
			    CIVILIA_Qry01_60_}----------------------------------------UPDATE _
			    CIVILIA_Qry01_61_UPDATE_DA_TMP_TO_Archivio _
			    CIVILIA_QryTb01_}----------------------------------------------@ _
			    CIVILIA_QryTb01_01_ATTI_ConteggioSERVIZI_TECNICI _
			    CIVILIA_QryTb01_01_ATTI_ConteggioTUTTI _
			    CIVILIA_QryTb01_01_ATTI_TMP_AccodaInArchivio _
			    CIVILIA_QryTb01_01_ATTI_WORK_TMP _
			    CIVILIA_QryTb01_05_ATTI_ASSEGNATI_DA_LAVORARE_TMP _
			    CIVILIA_QryTb01_10_}---------------------------------------GROUP _
			    CIVILIA_QryTb01_12_GRUPPO_ATTO _
			    CIVILIA_QryTb01_80_}--------------------------------------DELETE _
			    CIVILIA_QryTb01_80_01_DELETE_TMP

			'//QUERY_DI_GESTIONE_NECESSARIE_2 _
			    CIVILIA_QryTb05_00_}---------------------------------------ASSEG _
			    CIVILIA_QryTb05_01_ATTI_ASSEGNAZIONI _
			    CIVILIA_QryTb05_01_ATTI_ASSEGNAZIONI_TMP _
			    CIVILIA_QryTb05_01_RICERCHE_ATTI_ASSEGNAZIONI _
			    CIVILIA_QryTb05_60_}--------------------------------------INSERT _
			    CIVILIA_QryTb05_61_ATTI_TMP_AccodaInArchivio _
			    CIVILIA_QryTb05_80_}--------------------------------------DELETE _
			    CIVILIA_QryTb05_80_01_ATTI_ASSEGNAZIONI_TMP_DELETE _
			    GEST_MENU_Qry01_00_}-----------------------------------VOCI_MENU _
			    GEST_MENU_Qry01_01_VOCI_MENU_Cmb01 _
			    GEST_MENU_Qry02_000_}-----------------------------------Funzioni _
			    GEST_MENU_Qry02_001_FUNZIONI
			    

			'//TAB_CONTROLL
			'//========================================================================================================================================//
			'//Tipo           : Routine pubblica.
			'//Attività       : Gestione del Tab control
			'//Note           : ?
			'//Parametro      :
			'//Codice         : TabCtl1_Change.01
			'//FAQ            : @TAB@CONTROLL,@EVENTO@CAMBIO@PAGINA


			Private Sub TabCtl1_Change()


			'//MessaggiDiErrore
			Dim ProceduraMessaggioErrore_s As String
			Dim ProceduraAttivaEseguita_s As String
			 
			 
			'//Campo
			Dim CampoCercato_s As String

			'//Campi parametri
			Dim par_AnnoImp_i As Integer
			Dim par_CodiceTributo_s As String

			            
			    '//....
			On Error GoTo Err_TabCtl1_Change


			        
			        '//Imposto i parametri @tab@control@imposta
			        ProceduraAttivaEseguita_s = "TabCtl1_Change"
			        ProceduraMessaggioErrore_s = "Errore nella procedura di GESTIONE DEL TAB CONTROLL"
			        
			        
			        
			                    '//CONTROLLO OGGETTO PAGE DELL'INSIEME PAGES DI UNA TAB CONTROLL
			                    '//------------------------------------------------------------------------------------------------------//
			                    'Nota :Esempio di oggetto Page e insieme Pages
			                    'La routine evento riportata di seguito scorre tutti i controlli di
			                    'ogni pagina di un controllo Struttura a schede quando l'utente seleziona tale pagina.
			                    'Per provare questo esempio, creare una nuova maschera con un controllo Struttura a schede @CASELLA@COMBINATA@IMPOSTAZIONIinato TabCtl1
			                    'e imposta la relativa proprietà Su modifica della casella di testo.
			                    'Passare in visualizzazione Maschera e fare clic sulle diverse schede per scorrere i relativi controlli.
			                    
			                        Dim tbc As Control, pge As Page
			                        Dim ctl As Control
			                    
			                        ' Restituisce riferimento a controllo struttura a scheda dell'oggetto tab controll @TAB@CONTROL
			                        Set tbc = Me!TabCtl1
			                        ' Restituisce riferimento a pagina correntemente selezionata.
			                        Set pge = tbc.Pages(tbc.Value)
			                        ' Enumera i controlli sulla pagina correntemente selezionata.
			                        Debug.Print pge.Name & " Controlli:"
			                            For Each ctl In pge.Controls
			                                '//il nome dell'oggetto SOTTOFORM attivato
			                                Debug.Print "              ITERAZIONE DEL CONTROLLO TabCtl1 E SUE PROPRIETA           "
			                                Debug.Print "---------------------------------------------------------------------------"
			                                
			                                '//controllo della PAGINA
			                                Debug.Print "----------------- la pagina selezionata -------------------"
			                                Debug.Print "Indice della pagina selezionata"
			                                Debug.Print pge.PageIndex
			                                Debug.Print "Proprieta :Caption - Nome etichetta"
			                                Debug.Print pge.Caption
			                                
			                                '//controllo DELLA SOTTOFORM
			                                Debug.Print "----------------- la sottoform attiva ---------------------"
			                                Debug.Print "Proprietà Name (Nome elemento)                             "
			                                Debug.Print ctl.Name
			                                
			                                Debug.Print "Proprietà SourceObject (Oggetto origine)                   "
			                                Debug.Print ctl.SourceObject
			                                
			                                
			                                
			                                Debug.Print "---------------------------------------------------------------------------"
			                            Next ctl
			                        Debug.Print
			                    
			                    '//*** FINE ***
			                    '//CONTROLLO OGGETTO PAGE DELL'INSIEME PAGES DI UNA TAB CONTROLL
			                    '//------------------------------------------------------------------------------------------------------//
			            
			            
			            '//@INDEX.PAGINE@TAB.CONTROL@index
			            Select Case pge.PageIndex
			                
			                
			                
			                '//PAGINA 1
			                Case 0
			                
			                '//IMPOSTO LA COMBINATA 01 TAB CONTROLL PAG.01  @PAG.1
			                '//------------------------------------------------------------------------------------------------------//
			                '//Note: @MENU.PAG.01
			                '//MODELLO DI RIFERIMENTO DIRETTO:
			                        'Application.Forms("AAGESTFrm01_N01_GESTIONI")!Cmb_02.RowSourceType = "Elenco valori"
			                        'Application.Forms("AAGESTFrm01_N01_GESTIONI")!Cmb_02.RowSource = sSql

			                
			                            '//CALL FUNCTION  @CARICA@MENU@CMB
			                            '//#########################################################################//
			                            '//Nota: Chiami la funzione di impostazione dei menu e come parametro devi _
			                                inserire una stringa di identificazione del menu da caricare come ad _
			                                es. GER RAR MENU_INIZIALE. RESTITUISCO AL CHIAMANTE un stringa composita _
			                                con tutti i menu da caricare nella casella combinata.
			                                
			                                '//
			                                    
			                            
			                            '//#########################################################################//
			                        
			                '//------------------------------------------------------------------------------------------------------//
			                
			                
			                
			                '//PAGINA 2
			                Case 1
			                
			                '//IMPOSTO LA COMBINATA 01 TAB CONTROLL PAG.01  @PAG.1
			                '//------------------------------------------------------------------------------------------------------//
			                '//Note: @MENU.PAG.01
			                '//MODELLO DI RIFERIMENTO DIRETTO:
			                        'Application.Forms("AAGESTFrm01_N01_GESTIONI")!Cmb_02.RowSourceType = "Elenco valori"
			                        'Application.Forms("AAGESTFrm01_N01_GESTIONI")!Cmb_02.RowSource = sSql

			                
			                            '//CALL FUNCTION  @CARICA@MENU@CMB
			                            '//#########################################################################//
			                            '//Nota: Chiami la funzione di impostazione dei menu e come parametro devi _
			                                inserire una stringa di identificazione del menu da caricare come ad _
			                                es. GER RAR MENU_INIZIALE. RESTITUISCO AL CHIAMANTE un stringa composita _
			                                con tutti i menu da caricare nella casella combinata.
			                                
			                                '//
			                                
			                            
			                            '//#########################################################################//
			                        
			                '//------------------------------------------------------------------------------------------------------//
			                
			                '//PAGINA 3
			                Case 2
			                
			                '//IMPOSTO LA COMBINATA 01 TAB CONTROLL PAG.02  @ATTIWORK_TMP @PAG.02
			                '//------------------------------------------------------------------------------------------------------//
			                    
			                            '//CALL FUNCTION  @CARICA@MENU@CMB
			                            '//#########################################################################//
			                            '//Nota: Chiami la funzione di impostazione dei menu e come parametro devi _
			                                inserire una stringa di identificazione del menu da caricare come ad _
			                                es. GER RAR MENU_INIZIALE. RESTITUISCO AL CHIAMANTE un stringa composita _
			                                con tutti i menu da caricare nella casella combinata.
			                                
			                                '//
			                                    
			                            
			                            '//#########################################################################//
			                        
			                
			                '//------------------------------------------------------------------------------------------------------//
			            
			                
			                '//PAGINA 4
			                Case 3
			                
			                            '//CALL FUNCTION  @CARICA@MENU@CMB
			                            '//#########################################################################//
			                            '//Nota: Chiami la funzione di impostazione dei menu e come parametro devi _
			                                inserire una stringa di identificazione del menu da caricare come ad _
			                                es. GER RAR MENU_INIZIALE. RESTITUISCO AL CHIAMANTE un stringa composita _
			                                con tutti i menu da caricare nella casella combinata.
			                                
			                                '//
			                                 
			                            
			                            '//#########################################################################//
			                '//PAGINA 5
			                Case 4
			                
			                            '//CALL FUNCTION  @CARICA@MENU@CMB
			                            '//#########################################################################//
			                            '//Nota: Chiami la funzione di impostazione dei menu e come parametro devi _
			                                inserire una stringa di identificazione del menu da caricare come ad _
			                                es. GER RAR MENU_INIZIALE. RESTITUISCO AL CHIAMANTE un stringa composita _
			                                con tutti i menu da caricare nella casella combinata.
			                                
			                                '//
			                                  
			                            
			                            
			                            '//#########################################################################//
			                            
			                            
			                            
			                '//PAGINA 6
			                Case 5
			                
			                            '//CALL FUNCTION  @CARICA@MENU@CMB @MENU@BAT @MENU@PAG.5
			                            '//#########################################################################//
			                            '//Nota: Chiami la funzione di impostazione dei menu e come parametro devi _
			                                inserire una stringa di identificazione del menu da caricare come ad _
			                                es. GER RAR MENU_INIZIALE. RESTITUISCO AL CHIAMANTE un stringa composita _
			                                con tutti i menu da caricare nella casella combinata.
			                                
			                                '//
			                                   
			                                    'Me.SottoForm_06.Form.Requery
			                                    'Me.SottoForm_06.Form.Requery
			                                    'Me.SottoForm_06.Form.Recalc
			                                    'Me.SottoForm_06.Form.RecordSource = "WinRar_DF05Qry01_01_CODICE_ATTIV_tmp"
			                                   ' Me.SottoForm_06.Form.Requery
			                                    'Me.SottoForm_06.Form.Recalc
			                                    'Application.Forms("WINRAR_FrmTB01_01_GESTIONE_DATE_COD_ATTIV_TMP").recordosource = ""
			                                    
			                                    
			                            
			                            '//#########################################################################//
			                       
			                             
			                '//PAGINA 7
			                Case 6
			                
			                            '//CALL FUNCTION  @CARICA@MENU@CMB @MENU@BAT
			                            '//#########################################################################//
			                            '//Nota: Chiami la funzione di impostazione dei menu e come parametro devi _
			                                inserire una stringa di identificazione del menu da caricare come ad _
			                                es. GER RAR MENU_INIZIALE. RESTITUISCO AL CHIAMANTE un stringa composita _
			                                con tutti i menu da caricare nella casella combinata.
			                                
			                                '//
			                                  
			                                   
			                                    
			                            '//#########################################################################//
			                
			                
			                
			                '//PAGINA 8
			                Case 7
			                
			                            '//CALL FUNCTION  @CARICA@MENU@CMB @MENU@BAT @MENU@TAB.6
			                            '//#########################################################################//
			                            '//Nota: Chiami la funzione di impostazione dei menu e come parametro devi _
			                                inserire una stringa di identificazione del menu da caricare come ad _
			                                es. GER RAR MENU_INIZIALE. RESTITUISCO AL CHIAMANTE un stringa composita _
			                                con tutti i menu da caricare nella casella combinata.
			                                
			                                '//
			                                   
			                            
			                            
			                            '//#########################################################################//
			                       
			                            
			                            
			            End Select
			           
			                Me.Form.Recalc
			                Me.Requery
			   
			'//USCITA  E GESTIONE ERRORI
			'//..............................................................................................................


			Exit_TabCtl1_Change:
			    Exit Sub

			Err_TabCtl1_Change:
			 '//-------------------------------------------------------------------------------
			    MsgBox Err.Description & " - Errore Messaggio -> : " & ProceduraMessaggioErrore_s & " Procedura -> : " & ProceduraMessaggioErrore_s
			    Debug.Print ProceduraMessaggioErrore_s
			    Debug.Print ProceduraAttivaEseguita_s
			    Stop
			    Resume Exit_TabCtl1_Change
			'//-------------------------------------------------------------------------------
			        
			End Sub

			'//*** FINE ***
			'//TAB_CONTROLL
			'//===================================================

