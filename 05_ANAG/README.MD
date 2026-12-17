README.MD
	Note
		Progetto di gestione dell'anagrafe condominiale.



	ANAGRAFICA
		quando viene scelto il codice del condominio l'anagrafica deve visualizzare
		solo i condomini con il parametro codice condominio identico alla scelta.
		In alternativa esiste anche una sottoform relativa a tutti i condomini di tutti
		condomini.


	TABELLE
		ANAGR_TB01_PROPRIETARI					 	= la tabella di tutti i proprietari del 
													condominio 
		ANAGR_Tb02_PROPR_CONDOM						= tabella di associazione proprietari e
													delle proprieta condominiali
		ANAGR_Tb03_LOCAZIONI						= tabella delle locazioni invididua il
													proprietario ed il locatore.


 	FORM
 		ANAGR_FrmTb01_M01_01_GEST_ANAGRAFICA 		= gestisce l'anagrafica come corm master
 		ANAGR_FrmTb01_S01_CONDOMINI_TUTTI			= gestisce TUTTI i condomini con codice 
 													condominio A CUI E' ASSOCIATTO LA PROPRIETA
 														@Vedi@codice_(ANAGR_FrmTb01_S01)
 		ANAGR_FrmTb01_S02_MILL_ASS 					= gestisce i millesimi del condominio 
 													scelto nei parametri tmp 

 													
