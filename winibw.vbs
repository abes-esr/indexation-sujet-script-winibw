'(Declarations)

' ======================================================================
' DEBUT DU SCRIPT Indexation sujet RAMEAU pour WinIBW - version 2.0.0
' Le numéro de version est à modifier ici et à la fin du script
' ======================================================================

' Paramètre indexationSujetresultCount qui modifie le nombre de résultats de chaque modèle IA sous-jacent.
' Ce paramètre ne joue pas mécaniquement sur le nombre de suggestions affichées, 
' car la liste des suggestions dépend d'une phase de sélection parmi les résultats des modèles, selon deux facteurs complémentaires :
' 1/ une autre IA sélectionne les résultats renvoyés par les modèles selon leur pertinence ;
' 2/ les résultats communs à au moins deux modèles sont sélectionnés.
Dim indexationSujetresultCount
indexationSujetresultCount = "6"

' Longueur maximale de l'adresse ouverte dans le navigateur : au-delà de 2083 caractères, Windows la coupe sans prévenir
Dim indexationSujeturlMax
indexationSujeturlMax = 2000

Dim indexationSujetScriptEngine1
Set indexationSujetScriptEngine1 = nothing


Function indexationSujetencodeURL1(indexationSujetstr)
' Encode un texte (UTF-8) pour le passer en paramètre d'une adresse web
	if indexationSujetScriptEngine1 is nothing then
		Set indexationSujetScriptEngine1 = CreateObject("MSScriptControl.ScriptControl")
		indexationSujetScriptEngine1.Language = "JScript"
	end if
	indexationSujetencodeURL1 = indexationSujetScriptEngine1.Run("encodeURIComponent", indexationSujetstr & "")
End Function

Function indexationSujetjoindre(indexationSujetdebut, indexationSujetsuite)
' Met bout à bout deux morceaux de titre, séparés par un point sauf si le premier se termine déjà par une ponctuation
	Dim indexationSujetgauche, indexationSujetdroite
	indexationSujetgauche = Trim(indexationSujetdebut)
	indexationSujetdroite = Trim(indexationSujetsuite)
	if indexationSujetgauche = "" OR indexationSujetdroite = "" then
		indexationSujetjoindre = indexationSujetgauche & indexationSujetdroite
	elseif InStr(".!?:;", Right(indexationSujetgauche,1)) > 0 then
		indexationSujetjoindre = indexationSujetgauche & " " & indexationSujetdroite
	else
		indexationSujetjoindre = indexationSujetgauche & ". " & indexationSujetdroite
	end if
End Function

Function indexationSujetgetTagDollar(indexationSujettag,indexationSujetdollar) 
' Renvoie le contenu de toutes les sous-zones $dollar de la première zone tag
	Dim indexationSujetreturnValue, indexationSujetzone, indexationSujetsousZones, indexationSujetn
	indexationSujetreturnValue = ""

	Application.ActiveWindow.title.startOfBuffer (false)
	indexationSujetzone = Application.ActiveWindow.title.findTag(indexationSujettag, 0, true, true, false)
	indexationSujetsousZones = Split(indexationSujetzone,"$")
	For indexationSujetn = 1 To UBound(indexationSujetsousZones)
		if InStr(indexationSujetsousZones(indexationSujetn),indexationSujetdollar) = 1 then
			indexationSujetreturnValue = indexationSujetjoindre(indexationSujetreturnValue, Mid(indexationSujetsousZones(indexationSujetn),2))
		end if
	Next

	indexationSujetgetTagDollar = indexationSujetreturnValue
End Function

Function indexationSujetconstruitURL(indexationSujetresumee, indexationSujetformatReponse)
' Construit l'adresse d'appel à l'API à partir de la notice en cours et du résumé
' Attention : la lecture du titre déplace le curseur, il faut donc avoir lu la sélection avant
	Dim indexationSujetagent, indexationSujetPPN_aindexer, indexationSujettitres, indexationSujetresumeeUneLigne

	indexationSujetagent = Replace(Application.ActiveWindow.Variable("P3GUL")," ","")
	indexationSujetPPN_aindexer = Replace(Application.ActiveWindow.Variable("P3GPP")," ","")

	indexationSujettitres = indexationSujetgetTagDollar("200","a")
	indexationSujettitres = indexationSujetjoindre(indexationSujettitres, indexationSujetgetTagDollar("200","e"))
	indexationSujettitres = indexationSujetjoindre(indexationSujettitres, indexationSujetgetTagDollar("200","i"))
	indexationSujettitres = Replace(indexationSujettitres,"@","")
	Application.ActiveWindow.title.startOfBuffer (false)

	indexationSujetresumeeUneLigne = Replace(Replace(Replace(indexationSujetresumee, vbCrLf, " "), vbCr, " "), vbLf, " ")

	indexationSujetconstruitURL = "https://indexation-sujet.sudoc.fr/api/v1/rameau" & _
		"?docId=" & indexationSujetencodeURL1(indexationSujetPPN_aindexer) & _
		"&Title=" & indexationSujetencodeURL1(indexationSujettitres) & _
		"&Summary=" & indexationSujetencodeURL1(indexationSujetresumeeUneLigne) & _
		"&models=chains_e5-large_fr_only_mono,concepts_allMin_fr_only_mono,concepts_distiluse_fr_only_mono" & _
		"&aggregationType=intersection2models,llm" & _
		"&subjectsMaxCount=" & indexationSujetresultCount & _
		"&Agent=" & indexationSujetencodeURL1(indexationSujetagent) & _
		"&Format=" & indexationSujetformatReponse
End Function

Function indexationSujetappelleAPI(indexationSujeturl, indexationSujetmessageErreur)
' Appelle l'API et renvoie les suggestions. S'il n'y en a pas, renvoie "" et explique pourquoi dans indexationSujetmessageErreur
	Dim indexationSujetxhr, indexationSujetstatut, indexationSujetreponse
	indexationSujetappelleAPI = ""
	indexationSujetmessageErreur = ""
	indexationSujetstatut = 0
	indexationSujetreponse = ""

	on error resume next
	Set indexationSujetxhr = CreateObject("Microsoft.XMLHTTP")
	indexationSujetxhr.open "GET", indexationSujeturl, false
	indexationSujetxhr.send
	indexationSujetstatut = indexationSujetxhr.status
	indexationSujetreponse = indexationSujetxhr.responseText
	if Err.Number <> 0 then
		indexationSujetmessageErreur = "Le service de suggestions est injoignable. " & Err.Description
	end if
	on error goto 0

	if indexationSujetmessageErreur <> "" then Exit Function

	if indexationSujetstatut <> 200 then
		indexationSujetmessageErreur = "Le service de suggestions a renvoyé une erreur (code " & indexationSujetstatut & ")."
	elseif InStr(indexationSujetreponse,"$3") > 0 then
		indexationSujetappelleAPI = indexationSujetreponse
	elseif Trim(indexationSujetreponse) = "" then
		indexationSujetmessageErreur = "Aucune suggestion pour cette notice."
	else
		' Message du service, par exemple pour une bibliothèque non autorisée
		indexationSujetmessageErreur = indexationSujetreponse
	end if
End Function

Sub indexationSujetLetitbe()
' Fonction vide pour contourner un bug de WinIBW : copier/coller cette fonction avec tout le reste du code ci-dessus
End Sub


Sub NettoyageRameau()
' Supprime tous les $a et $x des lignes ayant un $3 par ailleurs :
' . les 606
' . les lignes sans 606 commençant par $3 (= les concepts à employer comme subdivision seulement)
	if Application.ActiveWindow.title is nothing then
		Application.ActiveWindow.Command "mod", False
	Else
		Dim indexationSujetniveau, indexationSujetretrait, indexationSujetdebut, indexationSujetoccurrence, indexationSujetzone, indexationSujetsousZones, indexationSujetn, indexationSujetnouvelleZone

		indexationSujetretrait = ""
		For indexationSujetniveau = 0 To 5			' Affichage hiérarchisé : un retrait supplémentaire pour chaque niveau enfant
			For each indexationSujetdebut in Array("606", "$3")
				For indexationSujetoccurrence = 0 To 99		' Simple garde-fou : on sort dès qu'il n'y a plus de ligne à ce niveau
					Application.ActiveWindow.title.startOfBuffer (false)
					indexationSujetzone = Application.ActiveWindow.title.findTag(indexationSujetretrait & indexationSujetdebut, indexationSujetoccurrence, true, true, false)
					if indexationSujetzone = "" then Exit For

					if InStr(indexationSujetzone,"$3") > 0 AND (InStr(indexationSujetzone,"$a") > 0 OR InStr(indexationSujetzone,"$x") > 0) then
						indexationSujetsousZones = Split(indexationSujetzone,"$")
						indexationSujetnouvelleZone = indexationSujetsousZones(0)		' Retrait, puis étiquette et indicateurs s'il y en a
						For indexationSujetn = 1 To UBound(indexationSujetsousZones)
							if InStr(indexationSujetsousZones(indexationSujetn),"a") <> 1 AND InStr(indexationSujetsousZones(indexationSujetn),"x") <> 1 then
								indexationSujetnouvelleZone = indexationSujetnouvelleZone & "$" & indexationSujetsousZones(indexationSujetn)
							end if
						Next
						' findTag a sélectionné la ligne : insertText la remplace
						Application.ActiveWindow.title.insertText(indexationSujetnouvelleZone)
					end if
				Next
			Next
			indexationSujetretrait = indexationSujetretrait & "   "		' Trois espaces par niveau de la hiérarchie
		Next
		Application.ActiveWindow.title.endOfBuffer (false)
	End If
End Sub

Sub AssistantRameauNavigateur()
' Renvoie les suggestions dans une page web, extérieure à WinIBW
	if Application.ActiveWindow.title is nothing then
		Application.ActiveWindow.Command "mod", False
	Else
		Dim indexationSujetresumee, indexationSujetlongueurInitiale, indexationSujetcoupure, indexationSujeturl
		indexationSujetresumee = Application.ActiveWindow.title.selection
		indexationSujetlongueurInitiale = Len(indexationSujetresumee)
		indexationSujeturl = indexationSujetconstruitURL(indexationSujetresumee, "html")

		' Résumé trop long pour une adresse web : on le raccourcit par la fin, sans couper de mot
		Do While Len(indexationSujeturl) > indexationSujeturlMax AND Len(indexationSujetresumee) > 0
			indexationSujetresumee = Left(indexationSujetresumee, Int(Len(indexationSujetresumee) * 0.9))
			indexationSujetcoupure = InStrRev(indexationSujetresumee, " ")
			if indexationSujetcoupure > 0 then indexationSujetresumee = Left(indexationSujetresumee, indexationSujetcoupure - 1)
			indexationSujeturl = indexationSujetconstruitURL(indexationSujetresumee, "html")
		Loop
		if Len(indexationSujetresumee) < indexationSujetlongueurInitiale then
			MsgBox "Le résumé sélectionné est trop long pour le navigateur : seuls les " & Len(indexationSujetresumee) & " premiers caractères sur " & indexationSujetlongueurInitiale & " sont envoyés." & vbCrLf & "Pour utiliser le résumé complet, lancez AssistantRameau."
		end if

		' Lance l'url dans le navigateur par défaut du poste
		Application.ShellExecute indexationSujeturl, 5, "open", ""
	End If
End Sub

Sub AssistantRameau()
' Renvoie les suggestions dans WinIBW, sans dépendance à Internet Explorer
	if Application.ActiveWindow.title is nothing then
		Application.ActiveWindow.Command "mod", False
	Else
		Dim indexationSujetresumee, indexationSujetsuggestions, indexationSujetmessageErreur
		indexationSujetresumee = Application.ActiveWindow.title.selection
		indexationSujetsuggestions = indexationSujetappelleAPI(indexationSujetconstruitURL(indexationSujetresumee, "text"), indexationSujetmessageErreur)

		if indexationSujetsuggestions = "" then
			' Rien n'est inséré dans la notice
			MsgBox indexationSujetmessageErreur
		else
			Application.ActiveWindow.title.endOfBuffer (false)
			Application.ActiveWindow.title.insertText(vbCrLf)
			Application.ActiveWindow.title.insertText("... Suggestions : " & vbCrLf)
			Application.ActiveWindow.title.insertText(indexationSujetsuggestions)
		end if
	End If
End Sub

' ======================================================================
' FIN DU SCRIPT Indexation sujet RAMEAU pour WinIBW - version 2.0.0
' ======================================================================
