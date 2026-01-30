<%
'	Display column headings
	sub displayHeadings()
		Response.Write("<tr class='tableHeading'>" & chr(10))
		Response.Write("<td></td>" & chr(10)) ' colored column
		Response.Write("<td align='center' valign='bottom'>&nbsp;<a href=""javascript:sortColumn('ID');"" class='tableHeadingLink'>ID#</a></td>" & chr(10))
		Response.Write("<td align='center' valign='bottom'><a href=""javascript:sortColumn('date');""' class='tableHeadingLink'>" & col3Label & "</a></td>" & chr(10))
		Response.Write("<td align='center' valign='bottom'><a href=""javascript:sortColumn('sex');"" class='tableHeadingLink'>Sex/<a><br><a href=""javascript:sortColumn('age');"" class='tableHeadingLink'>Age</a></td>" & chr(10))
		Response.Write("<td align='center' valign='bottom'>&nbsp;<a href=""javascript:sortColumn('edu');"" class='tableHeadingLink'>Edu.</a></td>" & chr(10))
		Response.Write("<td align='center' valign='bottom'><a href=""javascript:sortColumn('lastName');"" class='tableHeadingLink'>Name</a></td>" & chr(10))
		Response.Write("<td valign='bottom'><a href=""javascript:sortColumn('cMean');"" class='tableHeadingLink'>CM&nbsp;</a></td>" & chr(10))
		Response.Write("<td align='center' valign='bottom' colspan='9'><img src='images/style_names.gif' width='198' height='65' border='0' usemap='#styles'></td>" & chr(10))
		Response.Write("<td></td><td></td><td></td>" & chr(10)) ' graph / print / delete
		Response.Write("</tr>" & chr(10))
	'	displayHeadings = true
	end sub

	sub noRecords(idNum) ' error, redirect
		set rsDB = nothing
		if session("passAccess") then Response.Redirect("../kb/menu_inventory.asp?msgCode=1&search=hold")
		response.write("<br><b>Unable to locate version.</b>") 'jwtest
	end sub

'	SQL must be set and record set opened before using the function
	function displayRecordData(subTableWidth,subColSpan,subTotalRecordCount)
		rCount = 0
		mCount = 0
		'added nonbinary option 01172020
		fCount = 0
		nCount = 0
		uCount = 0

		if not rsDB.EOF and not rsDB.BOF then ' records found
		
			if subTotalRecordCount = 0 then call displayHeadings()
					
		'	lblDate = rsDB("lblDate")
			col3Label = "Date<br>submitted"
		'	if isNull(lblDate) or lblDate = "" or lblDate = " " then col3Label = "Original<br>ID#"
			lblVersion = rsDB("lblVersion") ' 13R (ASI), 13O (OASI), 13A ASSET, 13F,13M,13G, 13FO, 13MO, 13GO, 13C db comp., 13EM=360male, 13EF=360female
			
			inventoryColor = "#0165ff"
			lblInitials = "ASI"
			iconInitials = "ASI"
			
			if lblVersion = "13AR" then inventoryColor = "#86b9ee"
			if lblVersion = "13AR" then lblInitials = "A-ASI"
			if lblVersion = "13AR" then iconInitials = "ASP_ASI"
			
			if lblVersion = "13O" then inventoryColor = "#c43734"
			if lblVersion = "13O" then lblInitials = "OASI"
			if lblVersion = "13O" then iconInitials = "OASI"
			
			if lblVersion = "13AO" then inventoryColor = "#e29b9a"
			if lblVersion = "13AO" then lblInitials = "A-OASI"
			if lblVersion = "13AO" then iconInitials = "ASP_OASI"
			
			if lblVersion = "13EM" then inventoryColor = "#" & application("graphColor360M")
			if lblVersion = "13EM" then lblInitials = "Evaluator"
			if lblVersion = "13EM" then iconInitials = "Evaluator"
			
			if lblVersion = "13AEM" then inventoryColor = "#" & application("graphColor360M")
			if lblVersion = "13AEM" then lblInitials = "A-Evaluator"
			if lblVersion = "13AEM" then iconInitials = "Evaluator"
			
			if lblVersion = "13EF" then inventoryColor = "#" & application("graphColor360F")
			if lblVersion = "13EF" then lblInitials = "Evaluator"
			if lblVersion = "13EF" then iconInitials = "Evaluator"
			
			if lblVersion = "13AEF" then inventoryColor = "#" & application("graphColor360F")
			if lblVersion = "13AEF" then lblInitials = "A-Evaluator"
			if lblVersion = "13AEF" then iconInitials = "Evaluator"
			
			if lblVersion = "13A" then inventoryColor = "#ffcc99"
			if lblVersion = "13A" then lblInitials = "ASSET"
			if lblVersion = "13A" then iconInitials = "ASSET"
			
			if lblVersion = "13TA" then inventoryColor = "#ffcc99"
			if lblVersion = "13TA" then lblInitials = "Asset-T"
			if lblVersion = "13TA" then iconInitials = "ASSET"
			
			if lblVersion = "13PA" then inventoryColor = "#ffcc99"
			if lblVersion = "13PA" then lblInitials = "Asset-P"
			if lblVersion = "13PA" then iconInitials = "ASSET"
			
			if lblVersion = "13C" then inventoryColor = "#999999"
			if lblVersion = "13C" then lblInitials = "Composite"
			if lblVersion = "13C" then iconInitials = "Composite"
			
			Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & subTableWidth & "' height='2'></td></tr>" & chr(10))
			Response.Write("<tr><td valign='middle' width='20' bgcolor='" & inventoryColor & "'><a href='inventory.asp?search=yes&searchFilter=" & lblVersion & "&searchField=groupCode&searchText=" & groupCode & "'><img src='../images/text_" & lCase(iconInitials) & ".gif' border='0'></a></td>" & chr(10))' label
			Response.Write("<td colspan='" & colSpan & "' width='" & subTableWidth-20 & "'>" & chr(10))' cell contains the records / composites table
			Response.Write("<div align='center'><center>" & chr(10))
			Response.Write("<table class='tableFont' border='0' cellpadding='0' cellspacing='0' width='" & subTableWidth-20 & "'>" & chr(10))
			Response.Write(htmlTableSpacers1)
		
			rowFormat = "tableFont"
			while not rsDB.EOF ' display records
				emailLink = "&nbsp;"
				if lblVersion = "13C" then 
					ID = rsDB("compositeID")
					lblDate = FormatDateTime(rsDB("dateAdded"),vbShortDate)
					fullName = rsDB("title")
					if len(fullName) > 38 then fullName = left(fullName,37) & ".."
					personalPrivacy = false
					
				else
					ID = rsDB("ID")
					lblDate = FormatDateTime(rsDB("lblDate"),vbShortDate)
					firstName = rsDB("firstName")
					lastName = rsDB("lastName")
					if isNull(firstName) and isNull(lastName) then firstName = "No name on file"
					fullName = firstName & "&nbsp;" & lastName
					if sortBy = "lastName" then fullName = lastName & ", " & firstName
					if len(fullName) > 38 then fullName = left(fullName,37) & ".."
			
					email = rsDB("email")
					if email <> "" and not isNull(email) and email <> " " then
						emailLink = "<a href='mailto:" & email & "?subject=The Achieving Styles inventory" & "'><img src='../images/system/icon_envelope.gif' border='0' alt='Email " & firstName & " " & lastName & "'></a>"
						emailList = emailList & email & ","
					end if
					
					personalPrivacy = rsDB("personalPrivacy")
				end if

				'if personalPrivacy then fullName = "<font color='" & personalPrivacyColor & "'>" & fullName & "</font>"
				
				col3Text = lblDate
				if not(CBool(rsDB("activeRecord"))) then fullName = "<strike>" & fullName & "</strike>"
				
				if lblVersion <> "13A" and lblVersion <> "13TA" and lblVersion <> "13PA" and lblVersion <> "13C" then
					theAge = rsDB("age")
					theSex = rsDB("sex")
					comEdu = rsDB("completed_education")
				end if
				
				'add nonbinary option 01172020				
				if theSex = "1" then
					theSex = "M"
					mCount = mCount + 1
					elseif theSex = "2" then
						theSex = "F"
						fCount = fCount + 1
					elseif theSex = "3" then
							theSex = "N"
							nCount = nCount + 1
					else
						theSex="U"
						uCount = uCount + 1
				end if
				
				if not isNull(lastName) then lastName = replace(lastName," ","_")
				if isNull(lastName) then lastName = ""
			
'				Default display and link settings - use an ASI
				recDisplay = "inventory_display.asp?ID=" & ID
				printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
'				printLink = "<a href='../instruments/results.asp?view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
				
			'	graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'></a>"
			'	graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
		
				delLink = "<input type='hidden' name='box" & ID & "' value='false'><a href='javascript:addDel(" & ID & ")' onMouseOver='delHov(" & ID & ")' onMouseOut='delOut(" & ID & ")'><img src='../images/system/icon_delete.gif' name='del" & ID & "' width='20' height='20' border='0' alt='Select this record to be deleted'></a>"
				
				lblType = ""
				select case lblVersion ' update any links or images
					case "13A"
						fullName = rsDB("assetTitle")
						fullName = "<font color='#663300'>" & fullName & "</font>"
						recDisplay = "asset_edit.asp?ID=" & ID
						printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='../images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						delLink = "<input type='hidden' name='box" & ID & "999999' value='false'><a href='javascript:addDel(" & ID & "999999)' onMouseOver='delHov(" & ID & "999999)' onMouseOut='delOut(" & ID & "999999)'><img src='../images/system/icon_delete.gif' name='del" & ID & "999999' width='20' height='20' border='0' alt='Select this record to be deleted'></a>"
						lblType = "A"

					case "13TA"
						fullName = rsDB("assetTitle")
						fullName = "<font color='#663300'>" & fullName & "</font>"
						recDisplay = "asset_edit.asp?ID=" & ID
						printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='../images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						delLink = "<input type='hidden' name='box" & ID & "999999' value='false'><a href='javascript:addDel(" & ID & "999999)' onMouseOver='delHov(" & ID & "999999)' onMouseOut='delOut(" & ID & "999999)'><img src='../images/system/icon_delete.gif' name='del" & ID & "999999' width='20' height='20' border='0' alt='Select this record to be deleted'></a>"
						lblType = "TA"

					case "13PA"
						fullName = rsDB("assetTitle")
						fullName = "<font color='#663300'>" & fullName & "</font>"
						recDisplay = "asset_edit.asp?ID=" & ID
						printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='../images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						delLink = "<input type='hidden' name='box" & ID & "999999' value='false'><a href='javascript:addDel(" & ID & "999999)' onMouseOver='delHov(" & ID & "999999)' onMouseOut='delOut(" & ID & "999999)'><img src='../images/system/icon_delete.gif' name='del" & ID & "999999' width='20' height='20' border='0' alt='Select this record to be deleted'></a>"
						lblType = "PA"
						
					case "13C"
					'	fullName = rsDB("assetTitle")
					'	fullName = "<font color='#663300'>" & fullName & "</font>"
						recDisplay = "composites_db_edit.asp?compositeID=" & ID
						printLink = "<a href='../instruments/results.asp?passLevel=dbCompResults&view=true&ID=" & ID & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "C'><img src='../images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
		'				delLink = "<input type='hidden' name='box" & ID & "999999' value='false'><a href='javascript:addDel(" & ID & "999999)' onMouseOver='delHov(" & ID & "999999)' onMouseOut='delOut(" & ID & "999999)'><img src='../images/system/icon_delete.gif' name='del" & ID & "999999' width='20' height='20' border='0' alt='Select this record to be deleted'></a>"
						delLink = ""
						lblType = "C"
						
					case "13G","13F","13M","13GO","13FO","13MO"
						fullName = "<font color='#666666'>" & fullName & "</font>"
						printLink = "&nbsp;"'<a href='../instruments/results.asp?passLevel=dbCompResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ng=" & groupCode & "&lbl=" & lblVersion & "'><img src='../images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						lblType = "C"
					
					case "13O" 'OASI
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_female.gif' width='18' height='18' border='0'></a>"
					
					case "13AO" 'A-OASI
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_female.gif' width='18' height='18' border='0'></a>"
			
					case "13EM" ' 360 male
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>"
						printLink = "&nbsp;"
			
					case "13AEM" ' A-360 male
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>"
						printLink = "&nbsp;"
		
					case "13EF" ' 360 female
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>"
						printLink = "&nbsp;"
		
					case "13AEF" ' 3A-60 female
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>"
						printLink = "&nbsp;"
		
					case "13AR" 'A-ASI
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>"
		
					case else ' "13R"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>"
		
				end select
			
				if not session("deleteActive") then delLink = "&nbsp;"
				if not CBool(rsDB("activeRecord")) then delLink = "&nbsp;"				
				
				if personalPrivacy then
					if not(session("adminAccess")) then
						ID = "&nbsp;"
						fullName = "<font color='" & personalPrivacyColor & "'>Participant requested privacy</font>"
						'if email <> "" and not isNull(email) and email <> " " then emailLink = "private"
						'if phoneNum <> "" and not isNull(phoneNum) and phoneNum <> " " then phoneNum = "private"
					else
						fullName = "<font color='" & personalPrivacyColor & "'>" & fullName & "</font>"
					end if
				end if
				
				Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
				Response.Write("<td><a href='" & recDisplay & "' class='tableLink'>" & ID & lblType & "</a>&nbsp;</td>" & chr(10))' ID
				Response.Write("<td align='right'>" & col3Text & "&nbsp;&nbsp;&nbsp;</td>" & chr(10))' date
				Response.Write("<td>" & theSex & theAge & "</td>" & chr(10))' sex / age
				Response.Write("<td>" & comEdu & "&nbsp;&nbsp;</td>" & chr(10))' education
				Response.Write("<td>&nbsp;<a href='" & recDisplay & "' class='tableLink'>" & fullName & "</a></td>" & chr(10))' name
				if personalPrivacy and not(session("adminAccess")) then
					'no cumulative mean, individual scores, or graphs (12 columns)
					Response.Write("<td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td>")
				else
					Response.Write("<td>" & showOnePlace(rsDB("cMean")) & "</td>" & chr(10))' CM
					for count = 1 to 9
						Response.Write("<td>" & showOnePlace(rsDB("style" & count)) & "</td>" & chr(10))' Styles
					next
					Response.Write("<td align='center'>" & graphLink & "</td>" & chr(10))' graph
					Response.Write("<td align='center'>" & printLink & "</td>" & chr(10))' print
					Response.Write("<td>" & delLink & "</td>" & chr(10))	' delete
				end if
				Response.Write("</tr>" & chr(10))
				
				rsDB.MoveNext
				rCount = rCount + 1
				
				if rowFormat = "tableFont" then
					rowFormat = "tableFont2"
					else
						rowFormat = "tableFont"
				end if
			wend
	
			if rCount > 0 then
				Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10))
				'added nonbinary option 01172020
				Response.Write("<tr><td></td><td></td><td colspan='" & colSpan - 2 & "'><font color='#663300'>" & formatS(rCount,lblInitials & " inventory is",lblInitials & " inventories are") & " in this group. (" & formatS(fCount,"female","females") & ", " & formatS(mCount,"male","males") & ", " & formatS(nCount,"non-binary","non-binarys") & ", " & formatS(uCount,"undef.","undefs.") & ")</td></tr>" & chr(10))
			end if
		
		end if
	
		displayRecordData = rCount
	end function

	function showCompositeRow(subLblVer,subGroupCode,subCount)
	
		subGraphUrl = "../" & application("graphFolder") & "/graph_setup.asp?ng=" & subGroupCode & "&lbl=" & subLblVer
	'	subGraphIcon = "<a href='" & subGraphUrl & "'><img src='../images/system/icon_system_composites_group.gif' width='18' height='18' border='0'></a>"
		subGraphIcon = "<a href='" & subGraphUrl & "'><img src='../images/system/icon_graph_" & lCase(subLblVer) & ".gif' width='18' height='18' border='0'></a>"
		subPrintIcon = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=0&gc=" & subGroupCode & "&lbl=" & uCase(subLblVer) & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
		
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
			
			case "13EG"
				subGraphVersion = "Group Evaluator Composite"
				extraWhereSql = " AND (lblVersion='13EM' OR lblVersion='13EF')" ' calculate composite
				subPrintIcon = "&nbsp;"
			
			case "13AEG"
				subGraphVersion = "Group A-Evaluator Composite"
				extraWhereSql = " AND (lblVersion='13AEM' OR lblVersion='13AEF')" ' calculate composite
				subPrintIcon = "&nbsp;"
			
			case "13EM"
				subGraphVersion = "Male Evaluator Composite"
				extraWhereSql = " AND ((lblVersion='13EM' OR lblVersion='13EF') AND sex=1)" ' calculate composite
				subPrintIcon = "&nbsp;"
			
			case "13AEM"
				subGraphVersion = "Male A-Evaluator Composite"
				extraWhereSql = " AND ((lblVersion='13AEM' OR lblVersion='13AEF') AND sex=1)" ' calculate composite
				subPrintIcon = "&nbsp;"
			
			case "13EF"
				subGraphVersion = "Female Evaluator Composite"
				extraWhereSql = " AND ((lblVersion='13EM' OR lblVersion='13EF') AND sex=2)" ' calculate composite
				subPrintIcon = "&nbsp;"
			
			case "13AEF"
				subGraphVersion = "Female A-Evaluator Composite"
				extraWhereSql = " AND ((lblVersion='13AEM' OR lblVersion='13AEF') AND sex=2)" ' calculate composite
				subPrintIcon = "&nbsp;"
			
			case else
				'response.write "<br><b>lbl: " & lblVersion & ", sub: " & subGraphVersion & "</b>":response.end
				call noRecords(0) ' invalid lblVersion
				 
		end select
		
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")

		subSql = getCompositeSql(extraWhereSql,groupCode) ' display_style_scores
'		block8Data = block8Data & "<br>subSql=" & subSql

		rsDBfunction.Open subSql,instConn,1,1
		if not rsDBfunction.BOF and not rsDBfunction.EOF then ' record found
			subRowHtml = "<tr class='tableFont'>" & chr(10)
			subRowHtml = subRowHtml & "<td colspan='2'><a href='" & subGraphUrl & "' class='tableLink'>" & subGroupCode & replace(subLblVer,"13","") & "</a>&nbsp;</td>" & chr(10)
		'	subRowHtml = subRowHtml & "<td align='right'>" & setDate(date()) & "&nbsp;&nbsp;&nbsp;</td>" & chr(10)' date
			subRowHtml = subRowHtml & "<td>" &  showOnePlace(rsDBfunction("avgAge")) & "</td>" & chr(10)' age
			subRowHtml = subRowHtml & "<td>" & showOnePlace(rsDBfunction("avgEdu")) & "&nbsp;</td>" & chr(10)' education
'jw			if not session("adminAccess") then 'jw security
'jw				subRowHtml = subRowHtml & "<td>&nbsp;" & subGraphVersion & "</td>" & chr(10)' title - name
'jw			else
				subRowHtml = subRowHtml & "<td>&nbsp;<a href='" & subGraphUrl & "' class='tableLink'>" & subGraphVersion & "</a></td>" & chr(10)' title - name
'jw			end if
			subRowHtml = subRowHtml & "<td>" & showOnePlace(rsDBfunction("cMean")) & "</td>" & chr(10)' CM
			for count = 1 to 9
				subRowHtml = subRowHtml & "<td>" & showOnePlace(rsDBfunction("style" & count )) & "</td>" & chr(10)' Styles
			next
'jw			if not session("adminAccess") then 'jw security
'jw				subRowHtml = subRowHtml & "<td align='center'>&nbsp;</td>" & chr(10) ' graph
'jw				subRowHtml = subRowHtml & "<td align='center'>&nbsp;</td>" & chr(10) ' print
'jw				subRowHtml = subRowHtml & "<td>&nbsp;</td></tr>" & chr(10) ' delete
'jw			else
				subRowHtml = subRowHtml & "<td align='center'>" & subGraphIcon & "</td>" & chr(10) ' graph
				subRowHtml = subRowHtml & "<td align='center'>" & subPrintIcon & "</td>" & chr(10) ' print
				subRowHtml = subRowHtml & "<td>&nbsp;</td></tr>" & chr(10) ' delete
'jw			end if

	'		++++++ standard dev set
			if subCount = 0 then
				sdPercent = 0
			else                 
				sdPercent = round(CInt(rsDBfunction("rCount")) / subCount  * 100.00,0)
			end if
						
			subRowHtml = subRowHtml & "<tr class='tableFont2'>" & chr(10)
			subRowHtml = subRowHtml & "<td>&nbsp;</td>" & chr(10)
			subRowHtml = subRowHtml & "<td>&nbsp;</td>" & chr(10)
			subRowHtml = subRowHtml & "<td><font color='#996600'>" & showOnePlace(rsDBfunction("sdAge")) & "</td>" & chr(10)' age
			subRowHtml = subRowHtml & "<td><font color='#996600'>" & showOnePlace(rsDBfunction("sdEdu")) & "&nbsp;</td>" & chr(10)' education
			subRowHtml = subRowHtml & "<td>&nbsp;<font color='#996600'>" & sdPercent & "% SD</td>" & chr(10)' name
			subRowHtml = subRowHtml & "<td><font color='#996600'>" & showOnePlace(rsDBfunction("sdcMean")) & "</td>" & chr(10)' CM
			for count = 1 to 9
				subRowHtml = subRowHtml & "<td><font color='#996600'>" & showOnePlace(rsDBfunction("sdStyle" & count )) & "</td>" & chr(10)' Styles
			next
			subRowHtml = subRowHtml & "<td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td></tr>" & chr(10)' graph / print / delete
			
			showCompositeRow = subRowHtml
			
			else ' no record found
				showCompositeRow = "<tr><td colspan='" & colSpan & "'>No record found</td></tr>" & chr(10)
		
		end if
		
		if CInt(rsDBfunction("rCount")) < 2 then showCompositeRow = "" ' composites need more than one record
		
		rsDBfunction.Close
		set rsDBfunction = nothing
		
	end function	

	'	Display column headings
	sub displaySummaryDetailHeadings()
		block8Data = block8Data & "<tr><td colspan='" & sdColSpan & "'>&nbsp;</td></tr>" & chr(10)
		block8Data = block8Data & "<tr class='heading1'>" & chr(10)
		block8Data = block8Data & "  <td height='26' colspan='" & sdColSpan & "' style='border-bottom: 1px solid #000000;'>" & pageTitle & " Detail</td>" & chr(10)
		block8Data = block8Data & "  <td align='right' style='border-bottom: 1px solid #000000;'><img src='https://" & Application("domainName") & "/images/system/icon_system_reports_group.gif' alt='Group Summary Report' width='18' height='18' border='0'></td>" & chr(10)
		block8Data = block8Data & "</tr>" & chr(10)
		block8Data = block8Data & "<tr class='tableHeading'>" & chr(10)
		block8Data = block8Data & "<td></td>" & chr(10) ' colored column
		block8Data = block8Data & "<td align='center' valign='bottom'>&nbsp;<a href=""javascript:sortColumn('ID');"" class='tableHeadingLink'>ID#</a></td>" & chr(10)
		block8Data = block8Data & "<td align='center' valign='bottom'><a href=""javascript:sortColumn('date');""' class='tableHeadingLink'>" & col3Label & "</a></td>" & chr(10)
		block8Data = block8Data & "<td align='center' valign='bottom'><a href=""javascript:sortColumn('sex');"" class='tableHeadingLink'>Sex/<a><br><a href=""javascript:sortColumn('age');"" class='tableHeadingLink'>Age</a></td>" & chr(10)
		block8Data = block8Data & "<td align='center' valign='bottom'>&nbsp;<a href=""javascript:sortColumn('edu');"" class='tableHeadingLink'>Edu.</a></td>" & chr(10)
		block8Data = block8Data & "<td align='center' valign='bottom'><a href=""javascript:sortColumn('lastName');"" class='tableHeadingLink'>Name</a></td>" & chr(10)
		block8Data = block8Data & "<td valign='bottom'><a href=""javascript:sortColumn('cMean');"" class='tableHeadingLink'>CM&nbsp;</a></td>" & chr(10)
		block8Data = block8Data & "<td align='center' valign='bottom' colspan='9'><img src='images/style_names.gif' width='198' height='65' border='0' usemap='#styles'></td>" & chr(10)
		block8Data = block8Data & "<td></td><td></td><td></td>" & chr(10) ' graph / print / delete
		block8Data = block8Data & "</tr>" & chr(10)
	'	displayHeadings = true
	end sub

'	SQL must be set and record set opened before using the function
	function displaySummaryDetailData(subTableWidth,sdColSpan,subTotalRecordCount)
		rCount = 0
		mCount = 0
		fCount = 0
		nCount = 0
		uCount = 0

		if not rsDB.EOF and not rsDB.BOF then ' records found
		
			if subTotalRecordCount = 0 then call displaySummaryDetailHeadings()
					
		'	lblDate = rsDB("lblDate")
			col3Label = "Date<br>submitted"
		'	if isNull(lblDate) or lblDate = "" or lblDate = " " then col3Label = "Original<br>ID#"
			lblVersion = rsDB("lblVersion") ' 13R (ASI), 13O (OASI), 13A ASSET, 13F,13M,13G, 13FO, 13MO, 13GO, 13C db comp., 13EM=360male, 13EF=360female
			
			inventoryColor = "#9999cc"
			lblInitials = "ASI"
			iconInitials = "ASI"
			
			if lblVersion = "13AR" then inventoryColor = "#86b9ee"
			if lblVersion = "13AR" then lblInitials = "A-ASI"
			if lblVersion = "13AR" then iconInitials = "ASP_ASI"
			
			if lblVersion = "13O" then inventoryColor = "#c43734"
			if lblVersion = "13O" then lblInitials = "OASI"
			if lblVersion = "13O" then iconInitials = "OASI"
			
			if lblVersion = "13AO" then inventoryColor = "#e29b9a"
			if lblVersion = "13AO" then lblInitials = "A-OASI"
			if lblVersion = "13AO" then iconInitials = "ASP_OASI"
			
			if lblVersion = "13EM" then inventoryColor = "#" & application("graphColor360M")
			if lblVersion = "13EM" then lblInitials = "Evaluator"
			if lblVersion = "13EM" then iconInitials = "Evaluator"
			
			if lblVersion = "13AEM" then inventoryColor = "#" & application("graphColor360M")
			if lblVersion = "13AEM" then lblInitials = "A-Evaluator"
			if lblVersion = "13AEM" then iconInitials = "Evaluator"
			
			if lblVersion = "13EF" then inventoryColor = "#" & application("graphColor360F")
			if lblVersion = "13EF" then lblInitials = "Evaluator"
			if lblVersion = "13EF" then iconInitials = "Evaluator"
			
			if lblVersion = "13AEF" then inventoryColor = "#" & application("graphColor360F")
			if lblVersion = "13AEF" then lblInitials = "A-Evaluator"
			if lblVersion = "13AEF" then iconInitials = "Evaluator"
			
			if lblVersion = "13A" then inventoryColor = "#ffcc99"
			if lblVersion = "13A" then lblInitials = "ASSET"
			if lblVersion = "13A" then iconInitials = "ASSET"
			
			if lblVersion = "13TA" then inventoryColor = "#ffcc99"
			if lblVersion = "13TA" then lblInitials = "Asset-T"
			if lblVersion = "13TA" then iconInitials = "Asset"
			
			if lblVersion = "13PA" then inventoryColor = "#ffcc99"
			if lblVersion = "13PA" then lblInitials = "Asset-P"
			if lblVersion = "13PA" then iconInitials = "Asset"
			
			if lblVersion = "13C" then inventoryColor = "#999999"
			if lblVersion = "13C" then lblInitials = "Composite"
			if lblVersion = "13C" then iconInitials = "Composite"
			
			block8Data = block8Data & "<tr><td colspan='" & sdColSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & subTableWidth & "' height='2'></td></tr>" & chr(10)
			block8Data = block8Data & "<tr><td valign='middle' width='20' bgcolor='" & inventoryColor & "'><a href='inventory.asp?search=yes&searchFilter=" & lblVersion & "&searchField=groupCode&searchText=" & groupCode & "'><img src='../images/text_" & lCase(iconInitials) & ".gif' border='0'></a></td>" & chr(10)' label
			block8Data = block8Data & "<td colspan='" & sdColSpan & "' width='" & subTableWidth-20 & "'>" & chr(10)' cell contains the records / composites table
			block8Data = block8Data & "<div align='center'><center>" & chr(10)
			block8Data = block8Data & "<table class='tableFont' border='0' cellpadding='0' cellspacing='0' width='" & subTableWidth-20 & "'>" & chr(10)
			block8Data = block8Data & htmlTableSpacers1
		
			rowFormat = "tableFont"
			while not rsDB.EOF ' display records
				emailLink = "&nbsp;"
				if lblVersion = "13C" then 
					ID = rsDB("compositeID")
					lblDate = FormatDateTime(rsDB("dateAdded"),vbShortDate)
					fullName = rsDB("title")
					if len(fullName) > 38 then fullName = left(fullName,37) & ".."
					personalPrivacy = false
					
				else
					ID = rsDB("ID")
					lblDate = FormatDateTime(rsDB("lblDate"),vbShortDate)
					firstName = rsDB("firstName")
					lastName = rsDB("lastName")
					if isNull(firstName) and isNull(lastName) then firstName = "No name on file"
					fullName = firstName & "&nbsp;" & lastName
					if sortBy = "lastName" then fullName = lastName & ", " & firstName
					if len(fullName) > 38 then fullName = left(fullName,37) & ".."
			
					email = rsDB("email")
					if email <> "" and not isNull(email) and email <> " " then
						emailLink = "<a href='mailto:" & email & "?subject=The Achieving Styles inventory" & "'><img src='../images/system/icon_envelope.gif' border='0' alt='Email " & firstName & " " & lastName & "'></a>"
						emailList = emailList & email & ","
					end if
					
					personalPrivacy = rsDB("personalPrivacy")
				end if

				'if personalPrivacy then fullName = "<font color='" & personalPrivacyColor & "'>" & fullName & "</font>"
				
				col3Text = lblDate
				if not(CBool(rsDB("activeRecord"))) then fullName = "<strike>" & fullName & "</strike>"
				
				if lblVersion <> "13A" and lblVersion <> "13TA" and lblVersion <> "13PA" and lblVersion <> "13C" then
					theAge = rsDB("age")
					theSex = rsDB("sex")
					comEdu = rsDB("completed_education")
				end if
							
				'added nonbinary option 01172020
				if theSex = "1" then
					theSex = "M"
					mCount = mCount + 1
					elseif theSex = "2" then
						theSex = "F"
						fCount = fCount + 1
					elseif theSex = "3" then
						theSex = "N"
						nCount = nCount + 1
					else
						theSex="U"
						uCount = uCount + 1
				end if
				
				if not isNull(lastName) then lastName = replace(lastName," ","_")
				if isNull(lastName) then lastName = ""
			
'				Default display and link settings - use an ASI
				recDisplay = "inventory_display.asp?ID=" & ID
				grpDisplay = "group_user_edit.asp?ID=" & ID & "&lblV=" & lblVersion
				printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
'				printLink = "<a href='../instruments/results.asp?view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
				
			'	graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'></a>"
			'	graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
		
				delLink = "<input type='hidden' name='box" & ID & "' value='false'><a href='javascript:addDel(" & ID & ")' onMouseOver='delHov(" & ID & ")' onMouseOut='delOut(" & ID & ")'><img src='../images/system/icon_delete.gif' name='del" & ID & "' width='20' height='20' border='0' alt='Select this record to be deleted'></a>"
				
				lblType = ""
				select case lblVersion ' update any links or images
					case "13A"
						fullName = rsDB("assetTitle")
						fullName = "<font color='#663300'>" & fullName & "</font>"
						recDisplay = "asset_edit.asp?ID=" & ID
						printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='../images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						delLink = "<input type='hidden' name='box" & ID & "999999' value='false'><a href='javascript:addDel(" & ID & "999999)' onMouseOver='delHov(" & ID & "999999)' onMouseOut='delOut(" & ID & "999999)'><img src='../images/system/icon_delete.gif' name='del" & ID & "999999' width='20' height='20' border='0' alt='Select this record to be deleted'></a>"
						lblType = "A"

					case "13TA"
						fullName = rsDB("assetTitle")
						fullName = "<font color='#663300'>" & fullName & "</font>"
						recDisplay = "asset_edit.asp?ID=" & ID
						printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='../images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						delLink = "<input type='hidden' name='box" & ID & "999999' value='false'><a href='javascript:addDel(" & ID & "999999)' onMouseOver='delHov(" & ID & "999999)' onMouseOut='delOut(" & ID & "999999)'><img src='../images/system/icon_delete.gif' name='del" & ID & "999999' width='20' height='20' border='0' alt='Select this record to be deleted'></a>"
						lblType = "TA"

					case "13PA"
						fullName = rsDB("assetTitle")
						fullName = "<font color='#663300'>" & fullName & "</font>"
						recDisplay = "asset_edit.asp?ID=" & ID
						printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='../images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						delLink = "<input type='hidden' name='box" & ID & "999999' value='false'><a href='javascript:addDel(" & ID & "999999)' onMouseOver='delHov(" & ID & "999999)' onMouseOut='delOut(" & ID & "999999)'><img src='../images/system/icon_delete.gif' name='del" & ID & "999999' width='20' height='20' border='0' alt='Select this record to be deleted'></a>"
						lblType = "PA"
					
					case "13C"
					'	fullName = rsDB("assetTitle")
					'	fullName = "<font color='#663300'>" & fullName & "</font>"
						recDisplay = "composites_db_edit.asp?compositeID=" & ID
						printLink = "<a href='../instruments/results.asp?passLevel=dbCompResults&view=true&ID=" & ID & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "C'><img src='../images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
		'				delLink = "<input type='hidden' name='box" & ID & "999999' value='false'><a href='javascript:addDel(" & ID & "999999)' onMouseOver='delHov(" & ID & "999999)' onMouseOut='delOut(" & ID & "999999)'><img src='../images/system/icon_delete.gif' name='del" & ID & "999999' width='20' height='20' border='0' alt='Select this record to be deleted'></a>"
						delLink = ""
						lblType = "C"
						
					case "13G","13F","13M","13GO","13FO","13MO"
						fullName = "<font color='#666666'>" & fullName & "</font>"
						printLink = "&nbsp;"'<a href='../instruments/results.asp?passLevel=dbCompResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ng=" & groupCode & "&lbl=" & lblVersion & "'><img src='../images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						lblType = "C"
					
					case "13O"	'OASI
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_female.gif' width='18' height='18' border='0'></a>"
					
					case "13AO" 'A-OASI
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_female.gif' width='18' height='18' border='0'></a>"
			
					case "13EM" ' 360 male
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>"
						printLink = "&nbsp;"
			
					case "13AEM" ' A-360 male
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>"
						printLink = "&nbsp;"
		
					case "13EF" ' 360 female
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>"
						printLink = "&nbsp;"
		
					case "13AEF" ' A-360 female
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>"
						printLink = "&nbsp;"
		
					case "13AR" 'A-ASI
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>"
		
					case else ' "13R" 'ASI
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>"
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>"
		
				end select
			
				if not session("deleteActive") then delLink = "&nbsp;"
				if not CBool(rsDB("activeRecord")) then delLink = "&nbsp;"				
				
				if personalPrivacy then
					if not(session("adminAccess")) then
						ID = "&nbsp;"
						fullName = "<font color='" & personalPrivacyColor & "'>Participant requested privacy</font>"
						'if email <> "" and not isNull(email) and email <> " " then emailLink = "private"
						'if phoneNum <> "" and not isNull(phoneNum) and phoneNum <> " " then phoneNum = "private"
					else
						fullName = "<font color='" & personalPrivacyColor & "'>" & fullName & "</font>"
					end if
				end if

				recDisplayLnk = "../admin/" & recDisplay 'called from tools directory by admin or CP
				grpDisplayLnk = "../tools/" & grpDisplay
				block8Data = block8Data & "<tr class='" & rowFormat & "'>" & chr(10)
				if session("adminAccess") then
					block8Data = block8Data & "<td><a href='" & recDisplayLnk & "' class='tableLink'>" & ID & lblType & "</a>&nbsp;</td>" & chr(10)' ID
				else
					if personalPrivacy then
						block8Data = block8Data & "<td>" & ID & lblType & "&nbsp;</td>" & chr(10)' ID
					else
						block8Data = block8Data & "<td><a href='" & grpDisplayLnk & "' class='tableLink'>" & ID & lblType & "</a>&nbsp;</td>" & chr(10)' ID
					end if
				end if
				block8Data = block8Data & "<td align='right'>" & col3Text & "&nbsp;&nbsp;&nbsp;</td>" & chr(10)' date
				block8Data = block8Data & "<td>" & theSex & theAge & "</td>" & chr(10)' sex / age
				block8Data = block8Data & "<td>" & comEdu & "&nbsp;&nbsp;</td>" & chr(10)' education
				if session("adminAccess") then
					block8Data = block8Data & "<td>&nbsp;<a href='" & recDisplayLnk & "' class='tableLink'>" & fullName & "</a></td>" & chr(10)' name
				else
					if personalPrivacy then
						block8Data = block8Data & "<td>&nbsp;" & fullName & "</td>" & chr(10)' name
					else
						block8Data = block8Data & "<td>&nbsp;<a href='" & grpDisplayLnk & "' class='tableLink'>" & fullName & "</a></td>" & chr(10)' name
					end if
				end if
				if personalPrivacy and not(session("adminAccess")) then
					'no cumulative mean, individual scores, or graphs (12 columns)
					block8Data = block8Data & "<td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td>"
				else
					block8Data = block8Data & "<td>" & showOnePlace(rsDB("cMean")) & "</td>" & chr(10)' CM
					for count = 1 to 9
						block8Data = block8Data & "<td>" & showOnePlace(rsDB("style" & count)) & "</td>" & chr(10)' Styles
					next
					block8Data = block8Data & "<td align='center'>" & graphLink & "</td>" & chr(10)' graph
					block8Data = block8Data & "<td align='center'>" & printLink & "</td>" & chr(10)' print
					block8Data = block8Data & "<td>" & delLink & "</td>" & chr(10)	' delete
				end if
				block8Data = block8Data & "</tr>" & chr(10)
				
				rsDB.MoveNext
				rCount = rCount + 1
				
				if rowFormat = "tableFont" then
					rowFormat = "tableFont2"
					else
						rowFormat = "tableFont"
				end if
			wend
	
			if rCount > 0 then
				block8Data = block8Data & "<tr><td colspan='" & sdColSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10)
				'added nonbinary option 01172020
				block8Data = block8Data & "<tr><td></td><td></td><td colspan='" & sdColSpan - 2 & "'><font color='#663300'>" & formatS(rCount,lblInitials & " inventory is",lblInitials & " inventories are") & " in this group. (" & formatS(fCount,"female","females") & ", " & formatS(mCount,"male","males") & ", " & formatS(nCount,"non-binary","non-binarys") & ", " & formatS(uCount,"undef.","undefs.") & ")</td></tr>" & chr(10)
			end if
		
		end if
	
		displaySummaryDetailData = rCount
	end function

%>