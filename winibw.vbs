'(Declarations)

Dim  indexationSujetScriptEngine1
Dim  indexationSujetScriptEngine2

' Paramètre  indexationSujetresultCount qui modifie le nombre de résultats de chaque modèle IA sous-jacent.
' Ce paramètre ne joue pas mécaniquement sur le nombre de suggestions affichées, 
' car la liste des suggestions dépend d'une phase de sélection parmi les résultats des modèles, selon deux facteurs complémentaires :
' 1/ une autre IA sélectionne les résultats renvoyés par les modèles selon leur pertinence ;
' 2/ les résultats communs à au moins deux modèles sont sélectionnés.
Dim  indexationSujetresultCount
 indexationSujetresultCount = "6"


Set  indexationSujetScriptEngine1= nothing
Set  indexationSujetScriptEngine2= nothing




Function  indexationSujetencodeURL1(str)
    encoded =  indexationSujetScriptEngine1.Run("encodeURIComponent", str)

     indexationSujetencodeURL1 = encoded
End Function

Function  indexationSujetgetTagDollar(tag,dollar) 
	Dim returnValue
	returnValue=""

	Application.ActiveWindow.title.startOfBuffer (false)
	res = Application.ActiveWindow.title.findTag(tag, 0, true, true, false)
	sousZones=Split(res,"$")
	for each x in sousZones
		if InStr(x,dollar)=1 then
			returnValue = Replace(returnValue, ".", "") & ". " & Mid(x,2) 
		end if
		
	next
	
	 indexationSujetgetTagDollar= returnValue
End Function

Sub indexationSujetLetitbe()
' Fonction vide pour contourner un bug de WinIBW : copier/coller cette fonction avec tout le reste du code ci-dessus
End Sub


Sub z606withoutDollarsax()
' Supprime tous les $a et $x des lignes ayant un $3 par ailleurs :
' . les 606
' . les lignes sans 606 commençant par $3 (= les concepts à employer comme subdivision seulement)
	if Application.ActiveWindow.title is nothing then
		Application.ActiveWindow.Command "mod", False
	Else
		Dim niveau, retrait, debut, occurrence, zone, sousZones, n, nouvelleZone

		retrait = ""
		For niveau = 0 To 5			' Affichage hiérarchisé : un retrait supplémentaire pour chaque niveau enfant
			For each debut in Array("606", "$3")
				For occurrence = 0 To 99		' Simple garde-fou : on sort dès qu'il n'y a plus de ligne à ce niveau
					Application.ActiveWindow.title.startOfBuffer (false)
					zone = Application.ActiveWindow.title.findTag(retrait & debut, occurrence, true, true, false)
					if zone = "" then Exit For

					if InStr(zone,"$3") > 0 AND (InStr(zone,"$a") > 0 OR InStr(zone,"$x") > 0) then
						sousZones = Split(zone,"$")
						nouvelleZone = sousZones(0)		' Retrait, puis étiquette et indicateurs s'il y en a
						For n = 1 To UBound(sousZones)
							if InStr(sousZones(n),"a") <> 1 AND InStr(sousZones(n),"x") <> 1 then
								nouvelleZone = nouvelleZone & "$" & sousZones(n)
							end if
						Next
						' findTag a sélectionné la ligne : insertText la remplace
						Application.ActiveWindow.title.insertText(nouvelleZone)
					end if
				Next
			Next
			retrait = retrait & "   "		' Trois espaces par niveau de la hiérarchie
		Next
		Application.ActiveWindow.title.endOfBuffer (false)
	End If
End Sub

Sub AssistantRameauNavigateur()
' Renvoie les suggestions dans une page web, extérieure à WinIBW
	if Application.ActiveWindow.title is nothing then
		Application.ActiveWindow.Command "mod", False
	Else
		Dim agent
		agent = Replace(application.activeWindow.Variable("P3GUL")," ","")
		
		Dim PPN_aindexer
		PPN_aindexer = Replace(application.activeWindow.Variable("P3GPP")," ","")
	     				
		if  indexationSujetScriptEngine1 is nothing then
		    	Set  indexationSujetScriptEngine1 = CreateObject("scriptcontrol")
	    		 indexationSujetScriptEngine1.Language = "JScript"
	    	end if
	    		
		Dim resumee 
		resumee= application.activeWindow.title.selection
		resumee= Replace(resumee,"'","\x27")
		resumee= Replace(resumee,"&","\x26")

		Dim titre 
		titre = Replace( indexationSujetgetTagDollar("200","a"),"'","\x27")
		titre = Replace(titre,"&","\x26")
		Application.ActiveWindow.title.startOfBuffer (false)
		Dim sstitre 
		sstitre = Replace( indexationSujetgetTagDollar("200","e"),"'","\x27")
		sstitre = Replace(sstitre,"&","\x26")
		Application.ActiveWindow.title.startOfBuffer (false)
		Dim titrepartie 
		titrepartie = Replace( indexationSujetgetTagDollar("200","i"),"'","\x27")
		titrepartie = Replace(titrepartie ,"&","\x26")
		Application.ActiveWindow.title.startOfBuffer (false)
		Dim titres 
		titres = titre & ". " & sstitre & " " + titrepartie 
		titres = Replace(titres,"@","")
		MsgBox  titres 

		' Construit et lance l'url dans le navifateur par defaut du poste
		url ="https://indexation-sujet.sudoc.fr/api/v1/rameau?docId="+PPN_aindexer+"&Title="+ indexationSujetencodeURL1(titres)+"&Summary="+ indexationSujetencodeURL1(resumee)+"&models=chains_e5-large_fr_only_mono,concepts_allMin_fr_only_mono,concepts_distiluse_fr_only_mono&aggregationType=intersection2models,llm&subjectsMaxCount="+ indexationSujetresultCount+"&Agent="+agent+"&Format=html"
		Application.ShellExecute url, 5, "open", ""
	    	
		
	End If
End Sub

Sub AssistantRameau()
' Renvoie les suggestions dans WinIBW, sans dépendance à Internet Explorer
	Dim  indexationSujetScriptEngine3
	Set  indexationSujetScriptEngine3= nothing


	if Application.ActiveWindow.title is nothing then
		Application.ActiveWindow.Command "mod", False
	Else
		Dim agent
		agent = Replace(application.activeWindow.Variable("P3GUL")," ","")
		
		Dim PPN_aindexer
		PPN_aindexer = Replace(application.activeWindow.Variable("P3GPP")," ","")
	     	
	     	
	    		
		Dim resumee 
		resumee= application.activeWindow.title.selection
		resumee= Replace(resumee,"'","\x27")
		resumee= Replace(resumee,"&","\x26")

		Dim titre 
		titre = Replace( indexationSujetgetTagDollar("200","a"),"'","\x27")
		titre = Replace(titre,"&","\x26")
		Application.ActiveWindow.title.startOfBuffer (false)
		Dim sstitre 
		sstitre = Replace( indexationSujetgetTagDollar("200","e"),"'","\x27")
		sstitre = Replace(sstitre,"&","\x26")
		Application.ActiveWindow.title.startOfBuffer (false)
		Dim titrepartie 
		titrepartie = Replace( indexationSujetgetTagDollar("200","i"),"'","\x27")
		titrepartie = Replace(titrepartie ,"&","\x26")
		Application.ActiveWindow.title.startOfBuffer (false)
		Dim titres 
		titres = titre & ". " & sstitre & " " + titrepartie 
		titres = Replace(titres,"@","")

    	
    		if  indexationSujetScriptEngine3 is nothing then
		    	Set  indexationSujetScriptEngine3 = CreateObject("MSScriptControl.ScriptControl")
	    		 indexationSujetScriptEngine3.Language = "JScript"
	    	end if

    	
		js= "var xhr = new ActiveXObject(""Microsoft.XMLHTTP"");  " 				
		js=js & " function prod1(){"
        js=js & "titre= encodeURIComponent('" & titres  & "');"
		js=js & "abstract= encodeURIComponent('" & resumee  &"');"
		js=js & "agent = encodeURIComponent('" & agent  & "');"
		js=js & "PPN_aindexer = encodeURIComponent('" & PPN_aindexer & "');"
		js=js & "subjectsMaxCount = encodeURIComponent('" &  indexationSujetresultCount & "');"
		js=js & "error_srv= '';"
		js=js & "url ='https://indexation-sujet.sudoc.fr/api/v1/rameau?docId='+PPN_aindexer+'&Title='+titre+'&Summary='+abstract+'&models=chains_e5-large_fr_only_mono,concepts_allMin_fr_only_mono,concepts_distiluse_fr_only_mono&aggregationType=intersection2models,llm&subjectsMaxCount='+subjectsMaxCount+'&Agent='+agent+'&Format=text';"
		js=js & " try { "
		js=js & "xhr.open('GET', url,false); "
		js=js & "xhr.setRequestHeader('Content-Type','application/x-www-form-urlencoded; charset=ISO-8859-1'); "
		js=js & " xhr.send(); "
		js=js & " } catch (error) {  error_srv ='sur send:'+error.message;return error_srv;} "
				
		js=js & "return xhr.responseText}"


		With  indexationSujetScriptEngine3
		        .AddCode (js)
		        result = .Run("prod1")
		End With
		MsgBox result
		Application.ActiveWindow.title.endOfBuffer (false)
		on error resume next
		

		Application.ActiveWindow.title.insertText(vbCrLf)
		Application.ActiveWindow.title.insertText("... Suggestions : " & vbCrLf)
		Application.ActiveWindow.title.insertText(result)
		
   End If
   Set  indexationSujetScriptEngine3= nothing
End Sub

