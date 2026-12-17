ANAGR_Tb02_}---------------------------------------------------@
ANAGR_Tb02_PROPR_CONDOM


		Note
			@TB01@PROPRIETARI@CONDOMINIO_(Tabella ed oggetti per la gestione dei condomini proprietari)

			Questa tabella tabella associa I PROPRIETARI alle PROPRIETA IMMOBILIARI con le tabella e collega
			i PROPRIETARI ai loro LOCATARI mediante i subalterni in affitto.





	QUERY	
			ANAGR_QryTb02_}------------------------------------------------@
			ANAGR_QryTb02_S01_PROPR_CONDOM
				Note
					questa query gestisce i proprietari del condominio
						@Qry@TB01@PROPRIETARI@CONDOMINIO_(La  query che estrae i @PROPRIETARI del condominio)

				Schema

					SELECT 
						ANAGR_Tb02_PROPR_CONDOM.ID_lng, 
						ANAGR_Tb02_PROPR_CONDOM.SUB_i, 
						ANAGR_Tb02_PROPR_CONDOM.SUB_s, 
						ANAGR_Tb02_PROPR_CONDOM.TORRE_s, 
						ANAGR_Tb02_PROPR_CONDOM.INTERNO_s, 
						ANAGR_Tb02_PROPR_CONDOM.CODCOND_s, 
						ANAGR_Tb02_PROPR_CONDOM.NROSOGG_i, 
						ANAGR_Tb02_PROPR_CONDOM.CODPROPR_s, 
						ANAGR_Tb02_PROPR_CONDOM.TIPO_s, 
						ANAGR_Tb02_PROPR_CONDOM.CONDOMINI_s, 
						ANAGR_Tb02_PROPR_CONDOM.DENOMINAZIONE_s, 
						ANAGR_Tb02_PROPR_CONDOM.NOTA_ANAGR_s,
						ANAGR_Tb02_PROPR_CONDOM.NRO_TABELLA_s,
						ANAGR_Tb02_PROPR_CONDOM.COD_TABELLA_s,
						ANAGR_Tb02_PROPR_CONDOM.MILL_PROP_GEN_dbl

					FROM 
						ANAGR_Tb02_PROPR_CONDOM
					WITH OWNERACCESS OPTION;

			ANAGR_QryTb02_S01_CALC_TOT_TAB

			ANAGR_QryTb02_S01_PROPR_CONDOM_Ricerca
				Note
					questa qry ricerca il condomino

				schema
					
					SELECT 
						[CONDOMINI_s] & " " & [CODCOND_s] AS RICERCA, 
						ANAGR_Tb02_PROPR_CONDOM.CODCOND_s, 
						ANAGR_Tb02_PROPR_CONDOM.CODPROPR_s, 
						ANAGR_Tb02_PROPR_CONDOM.CONDOMINI_s, 
						ANAGR_Tb02_PROPR_CONDOM.INTERNO_s, 
						ANAGR_Tb02_PROPR_CONDOM.SUB_i, 
						ANAGR_Tb02_PROPR_CONDOM.TIPO_s,
						ANAGR_Tb02_PROPR_CONDOM.TORRE_s

					FROM 
						ANAGR_Tb02_PROPR_CONDOM
					WHERE 
						((([CONDOMINI_s] & " " & [CODCOND_s]) Like "*" & [digita condomino o codice] & "*"))
					WITH OWNERACCESS OPTION;




		

	FORM
		ANAGR_FrmTb02_}------------------------------------------------@
		ANAGR_FrmTb02_S01_PROPR_CONDOM
			Nota
				Form che visualizza i PROPRIETARI e gli immobili.
				 	Query sottostante ANAGR_QryTb02_S01_PROPR_CONDOM
				

	REPORT

	MACRO


	ATTIVITA
		TODO:COME AGGANCIARE I PROPRIETARI DEGLI IMMOBILI ALLA TABELLE
			