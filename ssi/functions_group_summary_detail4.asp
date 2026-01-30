<%

	function showOnePlace(value) ' turns 5 into 5.0
		if value = "" or isNull(value) then value = 0
		if isNumeric(value) then showOnePlace = formatNumber(value,1,-1,0)
	end function	

	function showCompositeRow(subLblVer,subGroupCode,subCount)
	
		subGraphUrl = "../" & application("graphFolder") & "/graph_setup.asp?ng=" & subGroupCode & "&lbl=" & subLblVer
	'	subGraphIcon = "<a href='" & subGraphUrl & "'><img src='../images/system/icon_system_composites_group.gif' width='18' height='18' border='0'></a>"
	
		select case subLblVer
			case "13G"
				subGraphVersion = "Group ASI Composite"
				extraWhereSql = " AND lblVersion='13R'" ' calculate composite

			case "13AG"
				subGraphVersion = "Group A-ASI Composite"
				extraWhereSql = " AND lblVersion='13AR'" ' calculate composite
				
			case "13M"
				subGraphVersion = "Male ASI Composite"
				extraWhereSql = " AND lblVersion='13R' AND sex=1" ' calculate composite
				
			case "13AM"
				subGraphVersion = "Male A-ASI Composite"
				extraWhereSql = " AND lblVersion='13AR' AND sex=1" ' calculate composite
			
			case "13F"
				subGraphVersion = "Female ASI Composite"
				extraWhereSql = " AND lblVersion='13R' AND sex=2" ' calculate composite
			
			case "13AF"
				subGraphVersion = "Female A-ASI Composite"
				extraWhereSql = " AND lblVersion='13AR' AND sex=2" ' calculate composite
				
			'add nonbinary 01252020
			case "13N"
				subGraphVersion = "Non-binary ASI Composite"
				extraWhereSql = " AND lblVersion='13R' AND sex=3" ' calculate composite
			
			case "13AN"
				subGraphVersion = "Non-binary A-ASI Composite"
				extraWhereSql = " AND lblVersion='13AR' AND sex=3" ' calculate composite
			
			case "13GO"
				subGraphVersion = "Group OASI Composite"
				extraWhereSql = " AND lblVersion='13O'" ' calculate composite
			
			case "13AGO"
				subGraphVersion = "Group A-OASI Composite"
				extraWhereSql = " AND lblVersion='13AO'" ' calculate composite
					
			case "13MO"
				subGraphVersion = "Male OASI Composite"
				extraWhereSql = " AND lblVersion='13O' AND sex=1" ' calculate composite
					
			case "13AMO"
				subGraphVersion = "Male A-OASI Composite"
				extraWhereSql = " AND lblVersion='13AO' AND sex=1" ' calculate composite
	
			case "13FO"
				subGraphVersion = "Female OASI Composite"
				extraWhereSql = " AND lblVersion='13O' AND sex=2" ' calculate composite
	
			case "13AFO"
				subGraphVersion = "Female A-OASI Composite"
				extraWhereSql = " AND lblVersion='13AO' AND sex=2" ' calculate composite
				
			'add nonbinary 01252020
			case "13NO"
				subGraphVersion = "Non-binary OASI Composite"
				extraWhereSql = " AND lblVersion='13O' AND sex=3" ' calculate composite
	
			case "13ANO"
				subGraphVersion = "Non-binary A-OASI Composite"
				extraWhereSql = " AND lblVersion='13AO' AND sex=3" ' calculate composite
			
			case "13EG"
				subGraphVersion = "Group Evaluator Composite"
				extraWhereSql = " AND (lblVersion='13EM' OR lblVersion='13EF')" ' calculate composite
			
			case "13AEG"
				subGraphVersion = "Group A-Evaluator Composite"
				extraWhereSql = " AND (lblVersion='13AEM' OR lblVersion='13AEF')" ' calculate composite
			
			case "13EM"
				subGraphVersion = "Male Evaluator Composite"
				extraWhereSql = " AND ((lblVersion='13EM' OR lblVersion='13EF') AND sex=1)" ' calculate composite
			
			case "13AEM"
				subGraphVersion = "Male A-Evaluator Composite"
				extraWhereSql = " AND ((lblVersion='13AEM' OR lblVersion='13AEF') AND sex=1)" ' calculate composite
			
			case "13EF"
				subGraphVersion = "Female Evaluator Composite"
				extraWhereSql = " AND ((lblVersion='13EM' OR lblVersion='13EF') AND sex=2)" ' calculate composite
			
			case "13AEF"
				subGraphVersion = "Female A-Evaluator Composite"
				extraWhereSql = " AND ((lblVersion='13AEM' OR lblVersion='13AEF') AND sex=2)" ' calculate composite
				
			'add nonbinary 01252020
			case "13EN"
				subGraphVersion = "Non-binary Evaluator Composite"
				extraWhereSql = " AND ((lblVersion='13EM' OR lblVersion='13EF') AND sex=3)" ' calculate composite
			
			case "13AEN"
				subGraphVersion = "Non-binary A-Evaluator Composite"
				extraWhereSql = " AND ((lblVersion='13AEM' OR lblVersion='13AEF') AND sex=3)" ' calculate composite
			
			case else
				'response.write "<br><b>lbl: " & lblVersion & ", sub: " & subGraphVersion & "</b>":response.end
				call noRecords(0) ' invalid lblVersion
				 
		end select
		
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")

		subSql = getCompositeSql(extraWhereSql,groupCode) ' display_style_scores
		Dim showCRArray()
		rsDBfunction.Open subSql,instConn, 1,1
			Dim i
			i = 0

		if not rsDBfunction.BOF and not rsDBfunction.EOF then ' record found
			ReDim Preserve showCRArray(26,i)
			showCRArray(0,i) = subGroupCode & replace(subLblVer,"13","") ' ID
			showCRArray(1,i) = showOnePlace(rsDBfunction("avgAge"))' age
			showCRArray(2,i) = showOnePlace(rsDBfunction("avgEdu")) ' education
			showCRArray(3,i) = subGraphVersion ' title - name
			showCRArray(4,i) = showOnePlace(rsDBfunction("cMean"))' CM
			for count = 1 to 9
				showCRArray(count + 4,i) = showOnePlace(rsDBfunction("style" & count )) ' Styles
			next


	'		++++++ standard dev set
			if subCount = 0 then
				sdPercent = 0
			else
				sdPercent = round(CInt(rsDBfunction("rCount")) / subCount  * 100.00,0)
			end if
						
			showCRArray(14,i) = showOnePlace(rsDBfunction("sdAge"))' SD age
			showCRArray(15,i) = showOnePlace(rsDBfunction("sdEdu")) ' SD education
			showCRArray(16,i) = sdPercent & "% SD" ' SD percent (goes in name column)
			showCRArray(17,i) = showOnePlace(rsDBfunction("sdcMean")) ' SD CM
			for count = 1 to 9
				showCRArray(count + 17,i) = showOnePlace(rsDBfunction("sdStyle" & count ))' Styles
			next
			
			'showCompositeRow = showCRArray
			response.write("<tr>")
			response.write("<td style='width:4%;'><span class='overlayLink' onclick=setOverlayIDv2('" & showCRArray(0,i) & "');>" & showCRArray(0,i) & "</span></td>") ' ID
			response.write("<td><a href='/tools/graph_setup.asp?lbl=" & subLblVer & "' target='_blank'>" & showCRArray(3,i) & " <span class='glyphicon glyphicon-new-window' style='font-size:12px;'></span></a><br>") ' composite type
			response.write("<span style='color:rgb(153, 102, 0);'>" & showCRArray(16,i) & "</span></td>") ' SD of composite
			response.write("<td style='width:1%;text-align:right;'>" & showCRArray(1,i) & "<br><span style='color:rgb(153, 102, 0);'>" & showCRArray(14,i) & "</span></td>") 'age, sd age
			response.write("<td style='width:1%;text-align:right;'>" & showCRArray(2,i) & "<br><span style='color:rgb(153, 102, 0);'>" & showCRArray(15,i) & "</td></td>") 'edu, sd edu

			count = 16
			For c1 = 4 To 13
				response.write("<td style='width:1%;text-align:right;'>" & showCRArray(c1,i) & "<br><span style='color:rgb(153, 102, 0);'>" & showCRArray(count + 1,i) & "</span></td>")
				count = count + 1
			next

			response.write("</tr>")
			
			else ' no record found
				showCompositeRow = "No record found" & chr(10)
		
		end if
   		if CInt(rsDBfunction("rCount")) < 2 then showCompositeRow = "" ' composites need more than one record

		
		rsDBfunction.Close
		set rsDBfunction = nothing
		
	end function
%>