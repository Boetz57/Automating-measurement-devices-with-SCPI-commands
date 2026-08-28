'̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅̅|
' SCRIPT de pilotage d'appareils utilisés pour des relevés optiques (IL) de longue durée.           |
'   Pour environnements Windows. Nécessite l'activation du client Telnet.                           |
'   Version : 1.0 (Octobre 2018).                                                                   |
'                                                                                                   |
'---------------------------------------------------------------------------------------------------|
' Le banc de test se compose :                                                                      |
' - d'une plateforme EXFO LTB-1-2 (IP:192.168.57.1) avec 2 modules incorporés :                     |
'	. une Source LASER : ID-'GPIB': LINS1                                                       |
'	. un Switch MEMS : ID-'GPIB': LINS2                                                         |
' - d'une plateforme EXFO LTB-1 (IP:192.168.57.2) avec un module Puissance-Metre : ID-'GPIB': LINS3 |
'___________________________________________________________________________________________________|

'-----------------------------------'
' INITIALISATIONS et DECLARATIONS : '
'-----------------------------------'
'language="VBScript"
Option Explicit ' Facilite la découverte d'erreurs de frappe (variables non déclarées...)
'On Error Resume Next
Dim Duree_Essai
Duree_Essai = inputbox ("Veuillez entrer la duree (en heures) :", "DUREE DE L'ESSAI", 1)
	If Duree_Essai="" Then
		Wscript.Quit
	End If
Dim Programme, Port_Telnet, Port, nbr_Port, Lg_Onde, nbr_fois_heure, Tempo, _
Tampon, fso_tampon, fso_sauvegarde, log, log_ligne, fichier_svg, NewFichier, data, i, Acq_Debut, _
Acq_Fin, Acq_Duree, Acq_Type, nb_cycles_mono, nb_cycles_2kHz, MessVoc
Dim inc(11) 'Tableau des 12 lignes à conserver dans le log Telnet (càd les 3*4 mesures d'IL 'Monocoup') :
	inc(0)=5 : inc(1)=9 : inc(2)=13 : inc(3)=17 : inc(4)=21 : inc(5)=25 : _
	inc(6)=29 : inc(7)=33 : inc(8)=37 : inc(9)=41 : inc(10)=45 : inc(11)=49
Dim Lambda(2) 'Tableau des 3 Longueurs d'ondes utilisés :
	Lambda(0)=1310
	Lambda(1)=1550
	Lambda(2)=1625
Port_Telnet = 5024
Tempo = 500 'Temporisation (en ms) utilisée après l'envoi de chaque commande (shell, telnet) pour bonne prise en compte.
Port=1 'Premier Port à utiliser sur les Instruments.
nbr_Port=4 'Nombre total de Ports sur les Instruments.
Tampon = "Log_Telnet.tmp" 'Fichier destiné à stocker le log Telnet.
Dim CSV_cree(2) ' Balise pour voir si les 3 fichiers 'CSV' de sauvegarde des mesures sont déjà créés.
	CSV_cree(0) = False : CSV_cree(1) = False : CSV_cree(2) = False
Const ForAppending = 8 'Argument permettant de rajouter des lignes sans écraser dans les fichiers 'CSV'.
Acq_Type = "Monocoup" 'Le mode d'acquisition par défaut est 'Monocoup'.
nb_cycles_mono = 0 'Nombre de fois que l'on est passé par la boucle des mesures 'Monocoup'.
nb_cycles_2kHz = 0 'Nombre de fois que l'on est passé par la boucle des mesures 'Microcoupures'.
MessVoc=""

'-----------------------------------------------------'
' CREATION DE L'ENVIRONNEMENT D'EXECUTION DU SCRIPT : '
'-----------------------------------------------------'
	Voix "Lancement du programme." 'Emet un message vocal.
	set Programme=CreateObject("WScript.Shell")	'Crée l'objet d'exécution du script.
	' Ouverture de la communication Telnet au PWmeter :
		Telnet_open "", "192.168.57.2" 'arg_log = "" ou (" -f " & Tampon)
	' Réglages des Instruments :				
		SCPI 3, ":MMEM:ACQ:DUR 0,1,0" 'Règle la durée d'acquisition à 1 minute.
		SCPI 3, ":SENS:FREQ:NCON 2604" 'Règle la fréquence d'échantillonnage à 2kHz.					
		For Port=1 to nbr_Port
			'SCPI 3, ":SENS" & Port & ":POW:REF:STAT 1" 'Initialisation du "Mode Relatif".
			SCPI 3, ":UNIT" & Port & ":POW DB" 'Règle l'Unité de Mesures en "dB".
			SCPI 3, ":SENS" & Port & ":AVER:STAT ON" 'Allume le mode "Moyennage des mesures".
			SCPI 3, ":SENS" & Port & ":AVER:COUN 30" 'Définit le nbr de points de moyannage.
			'SCPI 3, ":TRAC:POIN TRC" & Port& ",1" 'Nombre de points acquis par Port.
		Next
	' Fermeture de la communication et de Telnet :
		Telnet_quit "192.168.57.2"
	' Dire à la SourceLaser d'allumer ses 3 lambdas :
		' Commandes à laisser en commentaires,
		' car sources allumées manuellement pour stabilisation durant quelques min avant les mesures.
			'Telnet_open "", "192.168.57.1"
				'SCPI 1, ":SOUR:POW:STAT ON"
				'SCPI 1, ":SOUR:POW:ATT 2"
	' Ouverture de la communication Telnet au Switch :
		Telnet_open "", "192.168.57.1"
		' Faire une position de référence au Switch :
			'Programme.AppActivate "Telnet 192.168.57.1"
			'SCPI 2, ":ROUT:SCAN:ADJ"

'-----------------------------------------------------------------------------------'
' BOUCLES D'AUTOMATISATION DES MESURES DURANT TOUTE LA DUREE DES RELEVES OPTIQUES : '
'-----------------------------------------------------------------------------------'
For nbr_fois_heure = 1 to Duree_Essai*6 'Boucle répétée 6 fois par heure (6 relevés IL avec une période de 10min).
	Select Case Acq_Type
	
	Case "Monocoup"
		Acq_Debut = Now
		Voix "Acquisition monocoup." 'Emet un message vocal.
		'Beep 'Emet un son à chaque itération de la boucle de mesures "Monocoup".
		i=0 ' Utilisation dans la boucle de remplissage des fichiers 'CSV'.
		' Dire au Switch et au PWmeter de commuter sur la Source souhaitée (1310, 1550 et 1625 nm successivement).
			Telnet_open (" -f " & Tampon), "192.168.57.2" 'arg_log = "" ou (" -f " & Tampon)
			For Lg_Onde = 0 to 2
				'Pour le Switch :
					Programme.AppActivate "Telnet " & "192.168.57.1" : WScript.Sleep (Tempo) 'Donne le focus à la console Telnet "Switch".
					SCPI 2, ":ROUT:SCAN " & Lg_Onde+1
					WScript.Sleep (Tempo*6) 'Rajouter une tempo pour que le switch ait fini son déplacement (ADJ:AUTO 1 ?).
				For Port=1 to nbr_Port
				'Pour le PWmeter :
					Programme.AppActivate "Telnet " & "192.168.57.2" : WScript.Sleep (Tempo) 'Donne le focus à la console Telnet "PWmeter".
					SCPI 3, ":SENS" & Port & ":POW:WAV " & Lambda(Lg_Onde) & " nm" 'Règle le PowerMeter à la Lambda désirée.
				'Lancer la mesure sur PWmeter :
					WScript.Sleep (Tempo*2) 'Temporisation supplémentaire pour stabiliser la photodiode.
					Programme.AppActivate "Telnet " & "192.168.57.2" : WScript.Sleep (Tempo) 'Donne le focus à la console Telnet "PWmeter".
					SCPI 3, ":READ" & Port & ":POW:DC?"
				Next		
			Next
		' Fermeture de la communication et de Telnet :
			Telnet_quit "192.168.57.2"
		' Lecture du log Telnet et Stockage des mesures d'IL dans 3 fichiers de sauvegarde 'CSV' :
			Set fso_tampon=CreateObject("Scripting.FileSystemObject")
				log = fso_tampon.OpenTextFile(Tampon).ReadAll 'Lecture et stockage du log de Telnet.
				log_ligne = Split(log, VbNewline) 'Mise en forme.
				Set fso_tampon = Nothing
			For Lg_Onde = 0 to 2
				' Création du fichier de sauvegarde 'CSV' :
				Set fso_sauvegarde = WScript.CreateObject("Scripting.FileSystemObject")
				fichier_svg = "Releves_IL_" & Lambda(Lg_Onde) & ".csv"
				Set NewFichier = fso_sauvegarde.OpenTextFile(fichier_svg, ForAppending, True)
					If CSV_cree(Lg_Onde) = False Then
						' Création de la 1ère ligne (entêtes) du fichier 'CSV' :
						data = "Timer" & vbTab & "Port_1" & vbTab & "Port_2" & vbTab & "Port_3" & vbTab & "Port_4"
						NewFichier.WriteLine(data) ' Ecriture des entêtes dans le fichier 'CSV'.
					End If
					' Concaténation des données pour une nouvelle ligne du fichier 'CSV' :
					data = Acq_Debut & vbTab _
						& log_ligne(inc(i)) & vbTab _
						& log_ligne(inc(i+1)) & vbTab _
						& log_ligne(inc(i+2)) & vbTab _
						& log_ligne(inc(i+3))
						' Le caractère séparateur n'est pas "," mais 'Tabulation'.
					NewFichier.WriteLine(data) ' Ecriture des données dans le fichier 'CSV'.
					i=i+4 'Saut des lignes déjà lues.
				Set NewFichier = Nothing : Set fso_sauvegarde = Nothing
					CSV_cree(Lg_Onde) = True 'Pour ne pas recréer la ligne des entêtes dans le fichier 'CSV'.
			Next
			nb_cycles_mono = nb_cycles_mono + 1
			If nb_cycles_mono = 5 Then ' Pour passer en mode 'Microcoupures' à la 6ème mesure de l'heure courante.
				Acq_Type = "Microcoupures"
			End If
		Acq_Fin = Now
		Acq_Duree = DateDiff("s",Acq_Debut,Acq_Fin) ' Durée du script d'acquisition/sauvegarde en secondes
		WScript.Sleep ((10*60 - Acq_Duree)*1000) ' Pour attendre une période de 10 minutes.
		'WScript.Sleep (2000) 'Durée pour débogage uniquement.
	
	Case "Microcoupures" ' Acquisition et sauvegarde des mesures en mode rapide 'µ-coupures' (2kHz).
		Acq_Debut = Now
		Voix "Acquisition rapide." 'Emet un message vocal.
		'Beep : Beep 'Emet 2 sons pour indiquer le début de l'acquisition "Microcoupures".
		nb_cycles_2kHz = nb_cycles_2kHz + 1
		' Acquisitions rapides :
			Telnet_open "", "192.168.57.2" 'arg_log = "" ou (" -f " & Tampon)
			For Lg_Onde = 0 to 2
				'Pour le Switch :
					Programme.AppActivate "Telnet " & "192.168.57.1" : WScript.Sleep (Tempo) 'Donne le focus à la console Telnet "Switch".
					SCPI 2, ":ROUT:SCAN " & Lg_Onde+1
					WScript.Sleep (Tempo*6) 'Rajouter une tempo pour que le switch ait fini son déplacement (ADJ:AUTO 1 ?).
				For Port=1 to nbr_Port
				'Pour le PWmeter :
					Programme.AppActivate "Telnet " & "192.168.57.2" : WScript.Sleep (Tempo) 'Donne le focus à la console Telnet "PWmeter".
					SCPI 3, ":SENS" & Port & ":POW:WAV " & Lambda(Lg_Onde) & " nm" 'Règle le PowerMeter à la Lambda désirée.
				Next
				'Lancer la mesure sur PWmeter :
					WScript.Sleep (Tempo*2) 'Temporisation supplémentaire pour stabiliser les photodiodes.
					SCPI 3, ":MMEM:FNAM " & "IL-2kHz_" & nb_cycles_2kHz & "_" & Lambda(Lg_Onde) & ".csv" 'Nom du fichier d'enregistrement des mesures.
					SCPI 3, ":MMEM:ACQ 1, NCON" 'Lance la mesure à 2kHz durant 1 minute.
					'Programme.Popup "Acquisition à 2kHz" & vbCr & vbCr & "durant 2 minutes...",120, "PATIENTEZ...", 48
					WScript.Sleep (120000) 'Pause du script durant 2min pour réaliser l'acquisition et sauvegarder sur le LTB-1.
			Next
		' Fermeture de la communication et de Telnet :
			Telnet_quit "192.168.57.2"
		Acq_Type = "Monocoup" : nb_cycles_mono = 0
		Acq_Fin = Now
		Acq_Duree = DateDiff("s",Acq_Debut,Acq_Fin) ' Durée du script d'acquisition/sauvegarde en secondes
		WScript.Sleep ((10*60 - Acq_Duree)*1000) ' Pour attendre une période de 10 minutes.
		'WScript.Sleep (2000) 'Durée pour débogage uniquement.
		
	End Select
Next

' Extinction de la SourceLaser :
	Programme.AppActivate "Telnet " & "192.168.57.1" : WScript.Sleep (Tempo)
	For Lg_Onde = 1 to 3
		SCPI 1, ":SOUR" & Lg_Onde & ":POW:STAT OFF"
	Next
Telnet_quit "192.168.57.1"
Voix "Fin des mesures. A bientot." 'Emet un message vocal.
'Beep : Beep : Beep 'Emet 3 sons à la fin du script.
'Programme.Popup "! FELICITATIONS !" & vbCr & vbCr & "Les relevés IL sont terminés.",5, "FIN DU TEST", 48
Wscript.Quit

'--------------------------------------'
' Procédure d'envoi de commande SCPI : '
'--------------------------------------'
	Sub SCPI (ID_Instrument, Phrase)
		Dim Message
		Message = "LINS" & ID_Instrument & Phrase
		Programme.SendKeys Message
		WScript.Sleep (Tempo*2) : Programme.SendKeys ("{Enter}") : WScript.Sleep Tempo
	End Sub	

'--------------------------------------------------------------'
' Procédure pour ouvrir Telnet et la communication souhaitée : '
'--------------------------------------------------------------'
	Sub Telnet_open(arg_log, IP) 'arg_log = "" ou (" -f " & Tampon)
		Programme.run "telnet.exe" & arg_log
		WScript.Sleep (Tempo*3)
		Programme.SendKeys "open " & IP & " " & Port_Telnet
		WScript.Sleep (Tempo*3) : Programme.SendKeys ("{Enter}") : WScript.Sleep (Tempo*5)
	End Sub

'-----------------------------------------------------------'
' Procédure pour clôre la communication et quitter Telnet : '
'-----------------------------------------------------------'
	Sub Telnet_quit(IP)
		WScript.Sleep Tempo
		Programme.AppActivate "Telnet " & IP 'Donne le focus à la console Telnet concernée.
		WScript.Sleep Tempo
		Programme.Sendkeys "close" : WScript.Sleep (Tempo*3)
		Programme.SendKeys ("{Enter}") : WScript.Sleep (Tempo*8)
		Programme.SendKeys (" ") : WScript.Sleep (Tempo*3)
		Programme.SendKeys (" ") : WScript.Sleep (Tempo*8)
		Programme.SendKeys "   quit" : WScript.Sleep (Tempo*3)
		Programme.SendKeys ("{Enter}") : WScript.Sleep (Tempo*5)
	End Sub

'---------------------------------'
' Procédure pour émettre un son : '
'---------------------------------'
	Sub Beep()
		Programme.run "cmd.exe /c " : WScript.Sleep (Tempo)	
		Programme.SendKeys "@echo ^G" : WScript.Sleep (Tempo*2)
	End Sub
	
'-------------------------------------------'
' Procédure pour émettre un message vocal : '
'-------------------------------------------'
	Sub Voix(MessVoc)
		Dim objVoice
		Set objVoice = CreateObject("SAPI.SpVoice")
		objVoice.Speak MessVoc
	End Sub