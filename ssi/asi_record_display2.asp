<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	<!--#include virtual='/ssi/asi_record_display.asp'-->

'	used in:
'		recent.asp
'		inventory.asp
'		log display

'	Functions and subs:
'	getGroupRange
'	setUpRecordsSpacers
'	closeTable
'	setUpRecordsHeadings
'	displaySearchData
'	setUpLogTable
'	setUpLogHeadings
'	displayLogData
'	addStyleSortMap
'	setUpCompositeTable
'	setUpCompositeHeadings
'	setCount

	personalPrivacyColor = "#666633"
	
	sub getGroupRange()
'		Sets: lowGroup, highGroup, show9999, showUnused
'		Variables must be previously defined before calling the sub
		Set rsDbFunction = Server.CreateObject("ADODB.Recordset")
		SQL = "SELECT settings.lowGroup, settings.highGroup, settings.show9999, settings.showUnused FROM settings WHERE ID = " & session("adminID")
		rsDbFunction.Open SQL, adminConn , 0,1
		if not rsDbFunction.BOF and not rsDbFunction.EOF then ' set values from db
			lowGroup = rsDbFunction("lowGroup")
			highGroup = rsDbFunction("highGroup")
			show9999 = rsDbFunction("show9999")
			showUnused = rsDbFunction("showUnused")
		end if
		rsDbFunction.Close
		set rsDbFunction = nothing
	end sub
	

	sub setUpRecordsSpacers(subTableWidth,subColSpan)' ../ssi/asi_record_display.asp
		Response.Write("<tr><td width='60'><img src='../images/spacer.gif' width='60' height='1'></td>" & chr(10))
		Response.Write("	<td width='60'><img src='../images/spacer.gif' width='60' height='1'></td>" & chr(10))
		Response.Write("	<td width='50'><img src='../images/spacer.gif' width='50' height='1'></td>" & chr(10))
		Response.Write("	<td width='60'><img src='../images/spacer.gif' width='60' height='1'></td>" & chr(10))
		Response.Write("	<td width='" & subTableWidth-290 & "'><img src='../images/spacer.gif' width='" & subTableWidth-290 & "' height='1'></td>" & chr(10))
		Response.Write("	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>" & chr(10))
		Response.Write("	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>" & chr(10))
		Response.Write("	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>" & chr(10))
		Response.Write("</tr>" & chr(10))
	end sub
		
	sub closeTable(subTableWidth,subColSpan)' ../ssi/asi_record_display.asp
		Response.Write("<tr><td colspan='" & subColSpan & "'><img src='../images/spacer_h1.gif' width='" & subTableWidth & "' height='2'></td></tr>" & chr(10))
		Response.Write("</table></center></div>" & chr(10))
	end sub
	
'	sub setUpRecordsHeadings(subTableWidth,subColSpan)' ../ssi/asi_record_display.asp
'		Response.Write("<tr class='tableHeading'><td align='center' valign='bottom'>ID<br>number</td>" & chr(10))
'		Response.Write("	<td align='center' valign='bottom'>LBL<br>Date</td>" & chr(10))
'		Response.Write("	<td align='center' valign='bottom'>LBL<br>version</td>" & chr(10))
'		Response.Write("	<td align='center' valign='bottom'>Group<br>code</td>" & chr(10))
'		Response.Write("	<td align='left' valign='bottom'>&nbsp;User name</td>" & chr(10))
'		Response.Write("	<td align='center' valign='bottom'>&nbsp;</td>" & chr(10))' graph
'		Response.Write("	<td align='center' valign='bottom'>&nbsp;</td>" & chr(10))' results
'		Response.Write("	<td align='center' valign='bottom'>&nbsp;</td></tr>" & chr(10))' delete
'	'	Response.Write("<tr><td colspan='" & subColSpan & "'><img src='../images/spacer_h1.gif' width='" & subTableWidth & "' height='2'></td></tr>" & chr(10))
'	end sub
	
	sub displaySearchData(subTableWidth,subColSpan,subListCount)' ../ssi/asi_record_display.asp
		rowFormat = "tableFont"
		itemCount = 0
		if not session("adminAccess") then rsDB.filter = "groupCode = " & session("groupCode") 
		Do While Not rsDB.EOF
			lblType = ""
			ID = rsDB("ID")
			groupCode = rsDB("groupCode")
			lblVersion = rsDB("lblVersion") ' 13R (ASI), 13O (OASI), 13A ASSET,13TA,13PA 13F,13M,13G, 13FO, 13MO, 13GO
			
			lblDate = setDate(rsDB("lblDate"))
			dateAdded = setDate(rsDB("dateAdded"))
			dateUpdated = setDate(rsDB("dateUpdated"))
			dateDeleted = setDate(rsDB("dateDeleted"))
			deletedByAdminID = setDate(rsDB("deletedByAdminID"))
			ASIlanguage = setDate(rsDB("ASIlanguage")) ' 840=USA, 746=Thai
			
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			if isNull(firstName) and isNull(lastName) then firstName = "No name on file"
						
			fullName = firstName & "&nbsp;" & lastName
			if sortBy = "lastName" then
				fullName = lastName & ", " & firstName
			end if
			
			if lblVersion = "13A" then
				fullName = rsDB("assetTitle")
				if isNull(fullName) then fullName = "No title on file"
				lblType = "A"
			end if
			
			if lblVersion = "13TA" then
				fullName = rsDB("assetTitle")
				if isNull(fullName) then fullName = "No title on file"
				lblType = "TA"
			end if
			
			if lblVersion = "13PA" then
				fullName = rsDB("assetTitle")
				if isNull(fullName) then fullName = "No title on file"
				lblType = "PA"
			end if
			
			if len(fullName) > 38 then fullName = left(fullName,37) & ".."
			
			personalPrivacy = false ' default for composites
			if lblVersion = "13R" or lblVersion = "13O" or lblVersion = "13AR" or lblVersion = "13AO" or lblVersion = "13A" or lblVersion="13TA" or lblVersion = "13PA" then
				personalPrivacy = rsDB("personalPrivacy")
			end if
			if personalPrivacy then fullName = "<font color='" & personalPrivacyColor & "'>" & fullName & "</font>"
	
			theSex = "1" ' 1=male, 2=female
			if lblVersion = "13R" or lblVersion = "13O" or lblVersion = "13AR" or lblVersion = "13AO" then
				theSex = rsDB("sex")
			end if
			
'			Default display and link settings
			recDisplay = "inventory_display.asp?ID=" & ID
			printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & lastName & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
			
'			Response.Write("<br>lblVersion=" & lblVersion)
			
			select case lblVersion ' update any links or images
				case "13G","13F","13M","13GO","13FO","13MO","13C" ' should not occuur
		'			printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=0&gc=" & groupCode & "&lbl=" & uCase(lblVersion) & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
					printLink = "&nbsp;"
					graphLink = "&nbsp;"
					lblVersionHtml = "XXX"
					
		'		case "13C" ' should not occuur
		'			graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "C'><img src='../images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
		'			lblVersionHtml = "<font color='#" & application("graphColorComposite") & "'>" & lblVersion & "<font>"
		'			lblVersionHtml = "<font color='#666666'>" & lblVersion & "<font>"
			
		'		case "13G","13F","13M","13GO","13FO","13MO" ' should not occuur
		'			fullName = "<font color='#666666'>" & fullName & "</font>"
		'			graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ng=" & groupCode & "&lbl=" & lblVersion & "'><img src='../images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
'		'			lblVersionHtml = "<font color='#" & application("graphColorComposite") & "'>" & lblVersion & "<font>"
		'			lblVersionHtml = "<font color='#666666'>" & lblVersion & "<font>"
						
				case "13A","13TA","13PA"
		'			fullName = "<font color='#663300'>" & fullName & "</font>"
					recDisplay = "asset_edit.asp?ID=" & ID
					printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & lastName & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
					graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='../images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
					lblVersionHtml = "<font color='#" & application("graphColorAsset") & "'>" & lblVersion & "<font>"
			
				case "13O"
					graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_male.gif' width='18' height='18' border='0'></a>" ' male
					lblVersionHtml = "<font color='#" & application("graphColorOasiM") & "'>" & lblVersion & "<font>"
					if theSex = "2" then
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_female.gif' width='18' height='18' border='0'></a>" ' female
						lblVersionHtml = "<font color='#" & application("graphColorOasiF") & "'>" & lblVersion & "<font>"
					end if
			
				case "13AO"
					graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_male.gif' width='18' height='18' border='0'></a>" ' male
					lblVersionHtml = "<font color='#" & application("graphColorOasiM") & "'>" & lblVersion & "<font>"
					if theSex = "2" then
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_female.gif' width='18' height='18' border='0'></a>" ' female
						lblVersionHtml = "<font color='#" & application("graphColorOasiF") & "'>" & lblVersion & "<font>"
					end if
					
				case "13AR"
					graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>" ' male
					lblVersionHtml = "<font color='#" & application("graphColorAsiM") & "'>" & lblVersion & "<font>"
					if theSex = "2" then
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>" ' female
						lblVersionHtml = "<font color='#" & application("graphColorAsiF") & "'>" & lblVersion & "<font>"
					end if
					
				case else ' "13R"
					graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>" ' male
					lblVersionHtml = "<font color='#" & application("graphColorAsiM") & "'>" & lblVersion & "<font>"
					if theSex = "2" then
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>" ' female
						lblVersionHtml = "<font color='#" & application("graphColorAsiF") & "'>" & lblVersion & "<font>"
					end if
			end select
			
			if not(rsDB("activeRecord")) then fullName = "<strike>" & fullName & "</strike>"
			fullNameLink = "<a href='" & frameName & "_edit.asp?ID=" & ID & "' class='tableLink'>" & fullName & "</a>"
	
			delLink = "&nbsp;"
			if session("deleteActive") then
				if lblVersion = "13R" or lblVersion = "13O" then delLink = "<input type='hidden' name='box" & ID & "' value='false'><a href='javascript:addDel(" & ID & ")' onMouseOver='delHov(" & ID & ")' onMouseOut='delOut(" & ID & ")'><img src='../images/system/icon_delete.gif' name='del" & ID & "' width='20' height='20' border='0' alt='Select this record to be deleted'></a>"
				if lblVersion = "13A" or lblVersion = "13TA" or lblVersion = "13PA" then delLink = "<input type='hidden' name='box" & ID & "999999' value='false'><a href='javascript:addDel(" & ID & "999999)' onMouseOver='delHov(" & ID & "999999)' onMouseOut='delOut(" & ID & "999999)'><img src='../images/system/icon_delete.gif' name='del" & ID & "999999' width='20' height='20' border='0' alt='Select this record to be deleted'></a>"
			end if
			if not rsDB("activeRecord") then delLink = "&nbsp;"
			
			Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
			Response.Write("	<td align='center' height='20'><a href='" & recDisplay & "' class='tableLinkColored'>" & ID & lblType & "</a>" & "</td>" & chr(10))
			Response.Write("	<td align='right'>" & lblDate & "&nbsp;</td>" & chr(10))
			Response.Write("	<td align='center'>" & lblVersionHtml & "</td>" & chr(10))
			Response.Write("	<td align='center'><a href='groups_display.asp?groupCode=" & groupCode & "' class='tableLinkColored'>" & groupCode & "</a></td>" & chr(10))
			Response.Write("	<td>&nbsp;<a href='" & recDisplay & "' class='tableLinkColored'>" & fullName & "</a></td>" & chr(10))
			Response.Write("	<td align='center'>" & graphLink & "</td>" & chr(10))' graph
			Response.Write("	<td align='center'>" & printLink & "</td>" & chr(10))' print
			Response.Write("	<td>" & delLink & "</td>" & chr(10))	' delete
			Response.Write("</tr>" & chr(10))
			
			if rowFormat = "tableFont" then
				rowFormat = "tableFont2"
				else
					rowFormat = "tableFont"
			end if
			
			rsDB.MoveNext
			itemCount = itemCount + 1
			if itemCount => session("recordsPerPage") then exit do
			if subListCount <> 0 and itemCount => subListCount then exit do
		loop
		if rsDB.recordcount = 0 then Response.Write("<tr><td colspan='" & subColSpan & "' align='center'>There are no records available</td></tr>" & chr(10))
		
	end sub
	
'	used in log display
	sub setUpLogTable(subTableWidth,subColSpan)' ../ssi/asi_record_display.asp
		Response.Write("<div align='center'><center>" & chr(10))
		Response.Write("<table border='0' cellpadding='0' cellspacing='0' width='" & subTableWidth & "'>" & chr(10))
		Response.Write("<tr>" & chr(10))
		Response.Write("	<td width='40'><img src='../images/spacer.gif' width='40' height='1'></td>" & chr(10))
		Response.Write("	<td width='" & subTableWidth-450 & "'><img src='../images/spacer.gif' width='" & subTableWidth-450 & "' height='1'></td>" & chr(10))
		Response.Write("	<td width='60'><img src='../images/spacer.gif' width='60' height='1'></td>" & chr(10))
		Response.Write("	<td width='130'><img src='../images/spacer.gif' width='130' height='1'></td>" & chr(10))
		Response.Write("	<td width='30'><img src='../images/spacer.gif' width='30' height='1'></td>" & chr(10))
		Response.Write("	<td width='25'><img src='../images/spacer.gif' width='25' height='1'></td>" & chr(10))
		Response.Write("	<td width='25'><img src='../images/spacer.gif' width='25' height='1'></td>" & chr(10))
		Response.Write("	<td width='25'><img src='../images/spacer.gif' width='25' height='1'></td>" & chr(10))
		Response.Write("	<td width='25'><img src='../images/spacer.gif' width='25' height='1'></td>" & chr(10))
		Response.Write("	<td width='30'><img src='../images/spacer.gif' width='30' height='1'></td>" & chr(10))
		Response.Write("	<td width='30'><img src='../images/spacer.gif' width='30' height='1'></td>" & chr(10))
		Response.Write("	<td width='30'><img src='../images/spacer.gif' width='30' height='1'></td>" & chr(10)) ' Invoice
		Response.Write("</tr>" & chr(10))
	end sub

	sub setUpLogHeadings(subTableWidth,subColSpan,subPageName,targetPage)' pageName and targetPage used for framed and unframed log display' ../ssi/asi_record_display.asp
		Response.Write("<tr class='tableHeading2'><td valign='bottom' colspan='2'><a href=""javascript:sortColumn('groupCode')"" class='tableHeadingLink' target='" & targetPage & "'>Group code</a>&nbsp;<a href=""javascript:sortColumn('groupName')"" class='tableHeadingLink' target='" & targetPage & "'>and name</a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom' colspan='2'><a href=""javascript:sortColumn('dateCollected')"" class='tableHeadingLink' target='" & targetPage & "'>Date conducted</a>&nbsp;<a href=""javascript:sortColumn('ID')"" class='tableHeadingLink' target='" & targetPage & "'>and leader</a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom'><a href=""javascript:sortColumn('asiAllowed')"" class='tableHeadingLink' target='" & targetPage & "'><img src='../images/text_log_active.gif' border='0'></a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom'><a href=""javascript:sortColumn('asiCount')"" class='tableHeadingLink' target='" & targetPage & "'><img src='../images/text_log_13RN.gif' border='0'></a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom'><a href=""javascript:sortColumn('asiCountM')"" class='tableHeadingLink' target='" & targetPage & "'><img src='../images/text_log_13RM.gif' border='0'></a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom'><a href=""javascript:sortColumn('asiCountF')"" class='tableHeadingLink' target='" & targetPage & "'><img src='../images/text_log_13RF.gif' border='0'></a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom'><a href=""javascript:sortColumn('asiCountU')"" class='tableHeadingLink' target='" & targetPage & "'><img src='../images/text_log_13RU.gif' border='0'></a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom'><a href=""javascript:sortColumn('aspAsiCount')"" class='tableHeadingLink' target='" & targetPage & "'><img src='../images/text_log_13RN.gif' border='0'></a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom'><a href=""javascript:sortColumn('aspAsiCountM')"" class='tableHeadingLink' target='" & targetPage & "'><img src='../images/text_log_13RM.gif' border='0'></a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom'><a href=""javascript:sortColumn('aspAsiCountF')"" class='tableHeadingLink' target='" & targetPage & "'><img src='../images/text_log_13RF.gif' border='0'></a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom'><a href=""javascript:sortColumn('aspAsiCountU')"" class='tableHeadingLink' target='" & targetPage & "'><img src='../images/text_log_13RU.gif' border='0'></a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom'><a href=""javascript:sortColumn('oasiCount')"" class='tableHeadingLink' target='" & targetPage & "'><img src='../images/text_log_13O.gif' border='0'></a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom'><a href=""javascript:sortColumn('aspOasiCount')"" class='tableHeadingLink' target='" & targetPage & "'><img src='../images/text_log_13O.gif' border='0'></a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom'><a href=""javascript:sortColumn('assetCount')"" class='tableHeadingLink' target='" & targetPage & "'><img src='../images/text_log_13A.gif' border='0'></a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom'><a href=""javascript:sortColumn('assetTaskCount')"" class='tableHeadingLink' target='" & targetPage & "'><img src='../images/text_log_13A.gif' border='0'></a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom'><a href=""javascript:sortColumn('assetPosCount')"" class='tableHeadingLink' target='" & targetPage & "'><img src='../images/text_log_13A.gif' border='0'></a></td>" & chr(10))
		Response.Write("	<td align='center' valign='bottom'><a href=""javascript:sortColumn('dateClosed')"" class='tableHeadingLink' target='" & targetPage & "'><img src='../images/system/icon_system_orders.gif' border='0'></a></td>" & chr(10))
		Response.Write("</tr>" & chr(10))
		Response.Write("<tr><td colspan='" & subColSpan & "'><img src='../images/spacer_h1.gif' width='" & subTableWidth & "' height='2'></td></tr>" & chr(10))
	end sub
	
	sub displayLogData(subTableWidth,subColSpan,subPageName,targetPage)' ../ssi/asi_record_display.asp
		rowFormat = "tableFont"
		itemCount = 0
		if not session("adminAccess") then rsDB.filter = "groupCode = " & session("groupCode") 
		rCount = 0
		Do While Not rsDB.EOF
			rCount = rsDB.recordcount
			ID = rsDB("ID") ' account.ID
			logID = rsDB("logID")
			groupCode = rsDB("groupCode")
			groupCodeText = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='linkSmall' target='" & targetPage & "'>" & groupCode & "</a>"

			groupName = rsDB("groupName")
			if isNull(groupName) then groupName = "No name on file"
			if rsDB("groupTypeID") = 2 then ' 360 feedback group
				groupName = groupName & "&nbsp;<font color='#" & application("graphColor360") & "'>(360&deg; feedback group)</font>"
			end if
			
			if not(rsDB("activeRecord")) then groupName = "<strike>" & groupName & "</strike>"
'			groupNameText = "<a href='log_edit.asp?logID=" & logID & "' class='linkSmall' target='" & targetPage & "'>" & groupName & "</a>"
			groupNameText = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='linkSmall' target='" & targetPage & "'>" & groupName & "</a>"

'			if not session("adminAccess") then groupNameText = groupName
				
		'	leaderName = getGroupLeaderName("gc",groupCode) ' functions_record_display
			leaderName = getGroupLeaderName("",ID) ' functions_record_display
			if len(leaderName) > 38 then leaderName = left(leaderName,37) & ".."
			if not(rsDB("activeRecord")) then leaderName = "<strike>" & leaderName & "</strike>"
			leaderNameHtml = "<a href='leaders_edit.asp?ID=" & ID & "' class='tableLink' target='" & targetPage & "'>" & leaderName & "</a>"
			
			dateCollected = setDate(rsDB("dateCollected"))
			if isNull(dateCollected) then dateCollected="&nbsp;"
		
			activeCode = "&nbsp;"
			if rsDB("asiAllowed") or rsDB("oasiAllowed") or rsDB("assetAllowed") or rsDB("assetTaskAllowed") or rsDB("assetPosAllowed") or rsDB("aspAsiAllowed") or rsDB("aspOasiAllowed") then activeCode = "<img src='../images/system/icon_check.gif' alt='Password access for group " & groupCode & " is active'>"
		
			asiCount = rsDB("asiCount")				
			asiCountM = rsDB("asiCountM")				
			asiCountF = rsDB("asiCountF")
			asiCountU = rsDB("asiCountU")
			if isNull(asiCountU) then asiCountU="&nbsp;"
		
			aspAsiCount = rsDB("aspAsiCount")				
			aspAsiCountM = rsDB("aspAsiCountM")				
			aspAsiCountF = rsDB("aspAsiCountF")
			aspAsiCountU = rsDB("aspAsiCountU")
			if isNull(aspAsiCountU) then aspAsiCountU="&nbsp;"
			
			evaluatorCount = 0
			if rsDB("groupTypeID") = 2 then ' 360 feedback group
'				+++++	Get 360 focal group record count info
'				evaluatorCount = getEvaluatorCount(session("memberGroupCode"),0) ' functions_extras
'				-1 = not a 360 group, 0 = valid 360 feedback group; no evaluators, 1+ evaluator count
'				Get evaluatorCountMale and evaluatorCountFemale
				evaluatorCountMale = getEvaluatorCount(groupCode,1) ' functions_extras
				evaluatorCountFemale = getEvaluatorCount(groupCode,2) ' functions_extras
				evaluatorCount = evaluatorCountMale + evaluatorCountFemale
				if not isNumeric(evaluatorCount) or evaluatorCount < 0 then evaluatorCount = 0
				if not isNumeric(evaluatorCountFemale) or evaluatorCountFemale < 0 then evaluatorCountFemale = 0
				if not isNumeric(evaluatorCountMale) or evaluatorCountMale < 0 then evaluatorCountMale = 0
				
				if not isNull(asiCount) then asiCount = asiCount + evaluatorCount else asiCount = evaluatorCount
				if not isNull(asiCountM) then asiCountM = asiCountM + evaluatorCountMale else asiCountM = evaluatorCountMale
				if not isNull(asiCountF) then asiCountF = asiCountF + evaluatorCountFemale else asiCountF = evaluatorCountFemale
			end if
			
			aspEvalCount = 0
			if rsDB("groupTypeID") = 2 then ' A-360 feedback group
'				+++++	Get A-360 focal group record count info
'				evaluatorCount = getEvaluatorCount(session("memberGroupCode"),0) ' functions_extras
'				-1 = not a 360 group, 0 = valid 360 feedback group; no evaluators, 1+ evaluator count
'				Get evaluatorCountMale and evaluatorCountFemale
				aspEvalCountMale = getAspEvaluatorCount(groupCode,1) ' functions_extras
				aspEvalCountFemale = getAspEvaluatorCount(groupCode,2) ' functions_extras
				aspEvalCount = aspEvalCountMale + aspEvalCountFemale
				if not isNumeric(aspEvalCount) or aspEvalCount < 0 then aspEvalCount = 0
				if not isNumeric(aspEvalCountMale) or aspEvalCountMale < 0 then aspEvalCountMale = 0
				if not isNumeric(aspEvalCountFemale) or aspEvalCountFemale < 0 then aspEvalCountFemale = 0
				
				if not isNull(aspAsiCount) then aspAsiCount = aspAsiCount + aspEvalCount else aspAsiCount = aspEvalCount
				if not isNull(aspAsiCountM) then aspAsiCountM = aspAsiCountM + aspEvalCountMale else aspAsiCountM = aspEvalCountMale
				if not isNull(aspAsiCountF) then aspAsiCountF = aspAsiCountF + aspEvalCountFemale else aspAsiCountF = aspEvalCountFemale
				
			end if
			
			if isNull(asiCount) then asiCount="&nbsp;"
			if isNull(asiCountM) then asiCountM="&nbsp;"
			if isNull(asiCountF) then asiCountF="&nbsp;"
			
			if isNull(aspAsiCount) then aspAsiCount="&nbsp;"
			if isNull(aspAsiCountM) then aspAsiCountM="&nbsp;"
			if isNull(aspAsiCountF) then aspAsiCountF="&nbsp;"
			
			oasiCount = rsDB("oasiCount")
			if isNull(oasiCount) then oasiCount="&nbsp;"
			
			aspOasiCount = rsDB("aspOasiCount")
			if isNull(aspOasiCount) then aspOasiCount="&nbsp;"
			
			assetCount = rsDB("assetCount")
			if isNull(assetCount) then assetCount="&nbsp;"
			
			assetTaskCount = rsDB("assetTaskCount")
			if isNull(assetTaskCount) then assetTaskCount="&nbsp;"
			
			assetPosCount = rsDB("assetPosCount")
			if isNull(assetPosCount) then assetPosCount="&nbsp;"
			
'			+++++	Group open with no invoice by default, display Close group icon
			invoiceIDLink = "<a href='groups_close.asp?gc=" & groupCode & "' target='main'><img src='../images/system/icon_system_close_group.gif' width='18' height='18' border='0' alt='Close group'></a>"
			if not isNull(rsDB("dateClosed")) then ' group closed, display Add new invoice
				invoiceIDLink = "<a href='orders_edit.asp?orderID=0&ID=" & ID & "&gc=" & groupCode & "' target='main'><img src='../images/system/icon_system_orders_new.gif' width='18' height='18' border='0' alt='New order'></a>"
			end if
			lastInvoiceID = getInvoiceIDfromGroupCode(groupCode) ' check for invoice on file
			if lastInvoiceID > 0 then invoiceIDLink = "<a href='orders_display.asp?orderID=" & lastInvoiceID & "' class='linkSmall' target='main'>#" & lastInvoiceID & "</a>"
	
			Response.Write("<tr class='" & rowFormat & "' class='fontSmall'>" & chr(10))
			Response.Write("	<td height='18'>" & groupCodeText & "</td>" & chr(10))
			Response.Write("	<td>" & groupNameText & "</td>" & chr(10))
			Response.Write("	<td align='right'>" & dateCollected & "&nbsp;&nbsp;</td>" & chr(10))
			Response.Write("	<td>" & leaderNameHtml & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & activeCode & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & asiCount & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & asiCountM & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & asiCountF & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & asiCountU & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & aspAsiCount & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & aspAsiCountM & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & aspAsiCountF & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & aspAsiCountU & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & oasiCount & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & aspOasiCount & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & assetCount & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & assetTaskCount & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & assetPosCount & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & invoiceIDLink & "</td>" & chr(10))
			Response.Write("</tr>" & chr(10))
			
			if rowFormat = "tableFont" then
				rowFormat = "tableFont2"
				else
					rowFormat = "tableFont"
			end if
							
			rsDB.MoveNext
			itemCount = itemCount + 1
'			if itemCount => session("recordsPerPage") then exit do
'			if subListCount <> 0 and itemCount => subListCount then exit do
		loop
		
		groupFilterText = "&nbsp; (Groups " & lowGroup & " through " & highGroup
		if show9999 then groupFilterText = groupFilterText & "&nbsp;+ group 9999"
		groupFilterText = groupFilterText & " displaying )"
		if not session("adminAccess") then groupFilterText = "" ' do not display to Certified Practitioners
		if not allRecords then groupFilterText = ""

		call hr() 
		call showRecordCount(rCount,pageSingle,pageMultiple,rCountText,allRecords,frameName)'	6/11/2002
	
	end sub

	sub displayLogData2(subTableWidth,subColSpan,subPageName,targetPage)' ../ssi/asi_record_display.asp
		rowFormat = "tableFont"
		itemCount = 0
		if not session("adminAccess") then rsDB.filter = "groupCode = " & session("groupCode") 
		rCount = 0
		Do While Not rsDB.EOF
			rCount = rsDB.recordcount
			ID = rsDB("ID") ' account.ID
			logID = rsDB("logID")
			groupCode = rsDB("groupCode")
			groupCodeText = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='linkSmall' target='" & targetPage & "'>" & groupCode & "</a>"

			groupName = rsDB("groupName")
			if isNull(groupName) then groupName = "No name on file"
			if rsDB("groupTypeID") = 2 then ' 360 feedback group
				groupName = groupName & "&nbsp;<font color='#" & application("graphColor360") & "'>(360&deg; feedback group)</font>"
			end if
			
			if not(rsDB("activeRecord")) then groupName = "<strike>" & groupName & "</strike>"
'			groupNameText = "<a href='log_edit.asp?logID=" & logID & "' class='linkSmall' target='" & targetPage & "'>" & groupName & "</a>"
			groupNameText = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='linkSmall' target='" & targetPage & "'>" & groupName & "</a>"

'			if not session("adminAccess") then groupNameText = groupName
				
		'	leaderName = getGroupLeaderName("gc",groupCode) ' functions_record_display
			leaderName = getGroupLeaderName("",ID) ' functions_record_display
			if len(leaderName) > 38 then leaderName = left(leaderName,37) & ".."
			if not(rsDB("activeRecord")) then leaderName = "<strike>" & leaderName & "</strike>"
			leaderNameHtml = "<a href='leaders_edit.asp?ID=" & ID & "' class='tableLink' target='" & targetPage & "'>" & leaderName & "</a>"
			
			dateCollected = setDate(rsDB("dateCollected"))
			if isNull(dateCollected) then dateCollected="&nbsp;"
		
			activeCode = "&nbsp;"
			if rsDB("asiAllowed") or rsDB("oasiAllowed") or rsDB("assetAllowed") or rsDB("assetTaskAllowed") or rsDB("assetPosAllowed") or rsDB("aspAsiAllowed") or rsDB("aspOasiAllowed") then activeCode = "<img src='../images/system/icon_check.gif' alt='Password access for group " & groupCode & " is active'>"
		
			asiCount = rsDB("asiCount")				
		
			aspAsiCount = rsDB("aspAsiCount")				
			
			evaluatorCount = 0
			if rsDB("groupTypeID") = 2 then ' 360 feedback group
'				+++++	Get 360 focal group record count info
'				evaluatorCount = getEvaluatorCount(session("memberGroupCode"),0) ' functions_extras
'				-1 = not a 360 group, 0 = valid 360 feedback group; no evaluators, 1+ evaluator count
'				Get evaluatorCountMale and evaluatorCountFemale
				evaluatorCountMale = getEvaluatorCount(groupCode,1) ' functions_extras
				evaluatorCountFemale = getEvaluatorCount(groupCode,2) ' functions_extras
				evaluatorCount = evaluatorCountMale + evaluatorCountFemale
				if not isNumeric(evaluatorCount) or evaluatorCount < 0 then evaluatorCount = 0
				if not isNumeric(evaluatorCountFemale) or evaluatorCountFemale < 0 then evaluatorCountFemale = 0
				if not isNumeric(evaluatorCountMale) or evaluatorCountMale < 0 then evaluatorCountMale = 0
				
				if not isNull(asiCount) then asiCount = asiCount + evaluatorCount else asiCount = evaluatorCount
				if not isNull(asiCountM) then asiCountM = asiCountM + evaluatorCountMale else asiCountM = evaluatorCountMale
				if not isNull(asiCountF) then asiCountF = asiCountF + evaluatorCountFemale else asiCountF = evaluatorCountFemale
			end if
			
			aspEvalCount = 0
			if rsDB("groupTypeID") = 2 then ' A-360 feedback group
'				+++++	Get A-360 focal group record count info
'				evaluatorCount = getEvaluatorCount(session("memberGroupCode"),0) ' functions_extras
'				-1 = not a 360 group, 0 = valid 360 feedback group; no evaluators, 1+ evaluator count
'				Get evaluatorCountMale and evaluatorCountFemale
				aspEvalCountMale = getAspEvaluatorCount(groupCode,1) ' functions_extras
				aspEvalCountFemale = getAspEvaluatorCount(groupCode,2) ' functions_extras
				aspEvalCount = aspEvalCountMale + aspEvalCountFemale
				if not isNumeric(aspEvalCount) or aspEvalCount < 0 then aspEvalCount = 0
				if not isNumeric(aspEvalCountMale) or aspEvalCountMale < 0 then aspEvalCountMale = 0
				if not isNumeric(aspEvalCountFemale) or aspEvalCountFemale < 0 then aspEvalCountFemale = 0
				
				if not isNull(aspAsiCount) then aspAsiCount = aspAsiCount + aspEvalCount else aspAsiCount = aspEvalCount
				if not isNull(aspAsiCountM) then aspAsiCountM = aspAsiCountM + aspEvalCountMale else aspAsiCountM = aspEvalCountMale
				if not isNull(aspAsiCountF) then aspAsiCountF = aspAsiCountF + aspEvalCountFemale else aspAsiCountF = aspEvalCountFemale
				
			end if
			
			if isNull(asiCount) then asiCount="&nbsp;"
			if isNull(aspAsiCount) then aspAsiCount="&nbsp;"
			
			oasiCount = rsDB("oasiCount")
			if isNull(oasiCount) then oasiCount="&nbsp;"
			
			aspOasiCount = rsDB("aspOasiCount")
			if isNull(aspOasiCount) then aspOasiCount="&nbsp;"
			
			assetCount = rsDB("assetCount")
			if isNull(assetCount) then assetCount="&nbsp;"
			
			assetTaskCount = rsDB("assetTaskCount")
			if isNull(assetTaskCount) then assetTaskCount="&nbsp;"
			
			assetPosCount = rsDB("assetPosCount")
			if isNull(assetPosCount) then assetPosCount="&nbsp;"
			
'			+++++	Group open with no invoice by default, display Close group icon
			invoiceIDLink = "<a href='groups_close.asp?gc=" & groupCode & "' target='main'><img src='../images/system/icon_system_close_group.gif' width='18' height='18' border='0' alt='Close group'></a>"
			if not isNull(rsDB("dateClosed")) then ' group closed, display Add new invoice
				invoiceIDLink = "<a href='orders_edit.asp?orderID=0&ID=" & ID & "&gc=" & groupCode & "' target='main'><img src='../images/system/icon_system_orders_new.gif' width='18' height='18' border='0' alt='New order'></a>"
			end if
			lastInvoiceID = getInvoiceIDfromGroupCode(groupCode) ' check for invoice on file
			if lastInvoiceID > 0 then invoiceIDLink = "<a href='orders_display.asp?orderID=" & lastInvoiceID & "' class='linkSmall' target='main'>#" & lastInvoiceID & "</a>"
	
			Response.Write("<tr class='" & rowFormat & "' class='fontSmall'>" & chr(10))
			Response.Write("	<td height='18'>" & groupCodeText & "</td>" & chr(10))
			Response.Write("	<td>" & groupNameText & "</td>" & chr(10))
			Response.Write("	<td align='right'>" & dateCollected & "&nbsp;&nbsp;</td>" & chr(10))
			Response.Write("	<td>" & leaderNameHtml & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & activeCode & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & asiCount & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & aspAsiCount & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & oasiCount & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & aspOasiCount & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & assetCount & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & assetTaskCount & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & assetPosCount & "</td>" & chr(10))
			Response.Write("	<td align='center'>" & invoiceIDLink & "</td>" & chr(10))
			Response.Write("</tr>" & chr(10))
			
			if rowFormat = "tableFont" then
				rowFormat = "tableFont2"
				else
					rowFormat = "tableFont"
			end if
							
			rsDB.MoveNext
			itemCount = itemCount + 1
'			if itemCount => session("recordsPerPage") then exit do
'			if subListCount <> 0 and itemCount => subListCount then exit do
		loop
		
		groupFilterText = "&nbsp; (Groups " & lowGroup & " through " & highGroup
		if show9999 then groupFilterText = groupFilterText & "&nbsp;+ group 9999"
		groupFilterText = groupFilterText & " displaying )"
		if not session("adminAccess") then groupFilterText = "" ' do not display to Certified Practitioners
		if not allRecords then groupFilterText = ""

		call hr() 
		call showRecordCount(rCount,pageSingle,pageMultiple,rCountText,allRecords,frameName)'	6/11/2002
	
	end sub

	function getInvoiceIDfromGroupCode(subGroupCode)
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		rsDBfunction.Open "SELECT orders.orderID FROM orders WHERE groupCode=" & subGroupCode & " ORDER BY orderID DESC", recordsConn,1,1
		getInvoiceIDfromGroupCode = 0
		if not rsDBfunction.BOF and not rsDBfunction.EOF then ' record(s) found
			getInvoiceIDfromGroupCode = rsDBfunction("orderID")
		end if
		rsDBfunction.close
		set rsDBfunction = nothing
	end function
	
	sub addStyleSortMap()' ../ssi/asi_record_display.asp
%>
		<map name="styles">
			<area shape="rect" coords="0,0,21,65" href="javascript:sortColumn('intrinsic')">
			<area shape="rect" coords="22,0,43,65" href="javascript:sortColumn('competitive')">
			<area shape="rect" coords="44,0,65,65" href="javascript:sortColumn('power')">
			<area shape="rect" coords="66,0,87,65" href="javascript:sortColumn('personal')">
			<area shape="rect" coords="88,0,109,65" href="javascript:sortColumn('social')">
			<area shape="rect" coords="110,0,131,65" href="javascript:sortColumn('entrusting')">
			<area shape="rect" coords="132,0,153,65" href="javascript:sortColumn('collaborative')">
			<area shape="rect" coords="154,0,175,65" href="javascript:sortColumn('contributory')">
			<area shape="rect" coords="176,0,198,65" href="javascript:sortColumn('vicarious')">
		</map>
<%	end sub

	sub setUpCompositeTable(subTableWidth,subColSpan)' ../ssi/asi_record_display.asp
%>
		<tr>
			<td width="40"><img src="images/spacer.gif" height="1" width="40"></td><!-- comID-->
			<td width="60"><img src="images/spacer.gif" height="1" width="60"></td><!-- date-->
			<td width="196"><img src="images/spacer.gif" height="1" width="196"></td><!-- title-->
			<td width="20"><img src="images/spacer.gif" height="1" width="40"></td><!-- comCount-->
			<td width="30"><img src="images/spacer.gif" height="1" width="30"></td><!-- age-->
			<td width="30"><img src="images/spacer.gif" height="1" width="30"></td><!-- education-->
			<td width="26"><img src="images/spacer.gif" height="1" width="26"></td><!-- CM-->
			<td width="22"><img src="images/spacer.gif" height="1" width="22"></td><!-- style1-->
			<td width="22"><img src="images/spacer.gif" height="1" width="22"></td><!-- style2-->
			<td width="22"><img src="images/spacer.gif" height="1" width="22"></td><!-- style3-->
			<td width="22"><img src="images/spacer.gif" height="1" width="22"></td><!-- style4-->
			<td width="22"><img src="images/spacer.gif" height="1" width="22"></td><!-- style5-->
			<td width="22"><img src="images/spacer.gif" height="1" width="22"></td><!-- style6-->
			<td width="22"><img src="images/spacer.gif" height="1" width="22"></td><!-- style7-->
			<td width="22"><img src="images/spacer.gif" height="1" width="22"></td><!-- style8-->
			<td width="22"><img src="images/spacer.gif" height="1" width="22"></td><!-- style9-->
			<td width="20"><img src="images/spacer.gif" height="1" width="20"></td><!-- graph-->
		 </tr>
<%
	end sub
	
	sub setUpCompositeHeadings(subTableWidth,subColSpan)' ../ssi/asi_record_display.asp
%>
		 <tr class='tableHeading2'>
			<td align="center" valign="bottom">&nbsp;<a href="javascript:sortColumn('ID')" class="tableHeadingLink">ID#</a></td>
			<td align="center" valign="bottom"><a href="javascript:sortColumn('dateAdded')" class="tableHeadingLink">Date</a></td>
			<td align="Left" valign="bottom">&nbsp;<a href="javascript:sortColumn('title')" class="tableHeadingLink">Composite title</a></td>
			<td align="center" valign="bottom"><a href="javascript:sortColumn('comCount')" class="tableHeadingLink">Count</a></td>
			<td align="center" valign="bottom"><a href="javascript:sortColumn('avgAge')" class="tableHeadingLink">Avg.<br>Age</a></td>
			<td align="center" valign="bottom">&nbsp;<a href="javascript:sortColumn('avgEdu')" class="tableHeadingLink">Avg.<br>Edu.</a></td>
			<td align="center" valign="bottom"><a href="javascript:sortColumn('cMean')" class="tableHeadingLink">CM</a>&nbsp;</td>
			<td align="center" valign="bottom" colspan="9"><img src="images/style_names.gif" width="198" height="65" border="0" usemap="asi_record_display.asp#styles"></td>
			<td></td>
		 </tr>
		 <tr>
		   <td colspan="<%=subColSpan%>"><img src="../images/spacer_h1.gif" width="<%=subTableWidth%>" height="2"></td>
		 </tr>
<%	
	end sub
	
	
	sub setCount( gCode,showInfo ) ' used to recalculate ASI, OASI and ASSET record counts in log
		Set rsDbFunction = Server.CreateObject("ADODB.Recordset")
'		ASI total, male and female record counts
		SQL = "SELECT COUNT(contact.groupCode) AS asiCount FROM contact INNER JOIN Demog ON contact.ID=Demog.ID WHERE (lblVersion='13R') AND activeRecord=true AND contact.groupCode=" & gCode
		rsDbFunction.Open SQL,instConn,1,1
		asiCount = rsDbFunction("asiCount")
		rsDbFunction.Close
	
		SQL = "SELECT COUNT(contact.groupCode) AS asiCountM FROM contact INNER JOIN Demog ON contact.ID=Demog.ID WHERE (lblVersion='13R') AND activeRecord=true AND contact.groupCode=" & gCode & " AND demog.sex=1"' males
		rsDbFunction.Open SQL,instConn,1,1
		asiCountM = rsDbFunction("asiCountM")
		rsDbFunction.Close
			
		SQL = "SELECT COUNT(contact.groupCode) AS asiCountF FROM contact INNER JOIN Demog ON contact.ID=Demog.ID WHERE (lblVersion='13R') AND activeRecord=true AND contact.groupCode=" & gCode & " AND demog.sex=2"' females
		rsDbFunction.Open SQL,instConn,1,1
		asiCountF = rsDbFunction("asiCountF")
		rsDbFunction.Close
		
		asiCountU = asiCount - ( asiCountM + asiCountF )
		
'		A-ASI total, male and female record counts
		SQL = "SELECT COUNT(contact.groupCode) AS aspAsiCount FROM contact INNER JOIN Demog ON contact.ID=Demog.ID WHERE (lblVersion='13AR') AND activeRecord=true AND contact.groupCode=" & gCode
		rsDbFunction.Open SQL,instConn,1,1
		aspAsiCount = rsDbFunction("aspAsiCount")
		rsDbFunction.Close
	
		SQL = "SELECT COUNT(contact.groupCode) AS aspAsiCountM FROM contact INNER JOIN Demog ON contact.ID=Demog.ID WHERE (lblVersion='13AR') AND activeRecord=true AND contact.groupCode=" & gCode & " AND demog.sex=1"' males
		rsDbFunction.Open SQL,instConn,1,1
		aspAsiCountM = rsDbFunction("aspAsiCountM")
		rsDbFunction.Close
			
		SQL = "SELECT COUNT(contact.groupCode) AS aspAsiCountF FROM contact INNER JOIN Demog ON contact.ID=Demog.ID WHERE (lblVersion='13AR') AND activeRecord=true AND contact.groupCode=" & gCode & " AND demog.sex=2"' females
		rsDbFunction.Open SQL,instConn,1,1
		aspAsiCountF = rsDbFunction("aspAsiCountF")
		rsDbFunction.Close
		
		aspAsiCountU = aspAsiCount - ( aspAsiCountM + aspAsiCountF )
		
		SQL = "SELECT COUNT(contact.groupCode) AS oasiCount FROM contact INNER JOIN Demog ON contact.ID=Demog.ID WHERE (lblVersion='13O') AND activeRecord=true AND contact.groupCode=" & gCode
		rsDbFunction.Open SQL,instConn,1,1
		oasiCount = rsDbFunction("oasiCount") ' OASI
		rsDbFunction.Close
		
		SQL = "SELECT COUNT(contact.groupCode) AS aspOasiCount FROM contact INNER JOIN Demog ON contact.ID=Demog.ID WHERE (lblVersion='13AO') AND activeRecord=true AND contact.groupCode=" & gCode
		rsDbFunction.Open SQL,instConn,1,1
		aspOasiCount = rsDbFunction("aspOasiCount") ' A-OASI
		rsDbFunction.Close
		
		SQL = "SELECT COUNT(contact.groupCode) AS assetCount FROM contact WHERE lblVersion='13A' AND activeRecord=true AND contact.groupCode=" & gCode
		rsDbFunction.Open SQL,assetConn,1,1
		assetCount = rsDbFunction("assetCount") ' ASSET
		rsDbFunction.Close
		
		SQL = "SELECT COUNT(contact.groupCode) AS assetCount FROM contact WHERE lblVersion='13TA' AND activeRecord=true AND contact.groupCode=" & gCode
		rsDbFunction.Open SQL,assetConn,1,1
		assetTaskCount = rsDbFunction("assetCount") ' ASSET-T
		rsDbFunction.Close
		
		SQL = "SELECT COUNT(contact.groupCode) AS assetCount FROM contact WHERE lblVersion='13PA' AND activeRecord=true AND contact.groupCode=" & gCode
		rsDbFunction.Open SQL,assetConn,1,1
		assetPosCount = rsDbFunction("assetCount") ' ASSET-P
		rsDbFunction.Close
		
		'360 evaluators
		SQL = "SELECT COUNT(contact.groupCode) AS asi360Count FROM contact INNER JOIN Demog ON contact.ID=Demog.ID WHERE (lblVersion='13EM' or lblVersion='13EF') AND activeRecord=true AND contact.groupCode=" & gCode
		rsDbFunction.Open SQL,instConn,1,1
		asi360Count = rsDbFunction("asi360Count")
		rsDbFunction.Close
	
		SQL = "SELECT COUNT(contact.groupCode) AS asi360CountM FROM contact INNER JOIN Demog ON contact.ID=Demog.ID WHERE (lblVersion='13EM' or lblVersion='13EF') AND activeRecord=true AND contact.groupCode=" & gCode & " AND demog.sex=1"' males
		rsDbFunction.Open SQL,instConn,1,1
		asi360CountM = rsDbFunction("asi360CountM")
		rsDbFunction.Close
			
		SQL = "SELECT COUNT(contact.groupCode) AS asi360CountF FROM contact INNER JOIN Demog ON contact.ID=Demog.ID WHERE (lblVersion='13EM' or lblVersion='13EF') AND activeRecord=true AND contact.groupCode=" & gCode & " AND demog.sex=2"' females
		rsDbFunction.Open SQL,instConn,1,1
		asi360CountF = rsDbFunction("asi360CountF")
		rsDbFunction.Close
		
		asi360CountU = asi360Count - ( asi360CountM + asi360CountF )
		
		'A-360 evaluators
		SQL = "SELECT COUNT(contact.groupCode) AS aspAsi360Count FROM contact INNER JOIN Demog ON contact.ID=Demog.ID WHERE (lblVersion='13AEM' or lblVersion='13AEF') AND activeRecord=true AND contact.groupCode=" & gCode
		rsDbFunction.Open SQL,instConn,1,1
		aspAsi360Count = rsDbFunction("aspAsi360Count")
		rsDbFunction.Close
	
		SQL = "SELECT COUNT(contact.groupCode) AS aspAsi360CountM FROM contact INNER JOIN Demog ON contact.ID=Demog.ID WHERE (lblVersion='13AEM' or lblVersion='13AEF') AND activeRecord=true AND contact.groupCode=" & gCode & " AND demog.sex=1"' males
		rsDbFunction.Open SQL,instConn,1,1
		aspAsi360CountM = rsDbFunction("aspAsi360CountM")
		rsDbFunction.Close
			
		SQL = "SELECT COUNT(contact.groupCode) AS aspAsi360CountF FROM contact INNER JOIN Demog ON contact.ID=Demog.ID WHERE (lblVersion='13AEM' or lblVersion='13AEF') AND activeRecord=true AND contact.groupCode=" & gCode & " AND demog.sex=2"' females
		rsDbFunction.Open SQL,instConn,1,1
		aspAsi360CountF = rsDbFunction("aspAsi360CountF")
		rsDbFunction.Close
		
		aspAsi360CountU = aspAsi360Count - ( aspAsi360CountM + aspAsi360CountF )
		
		set rsDbFunction = nothing
		
'		get original values
		orgAsiCount = rsDB("asiCount")
		orgAsiCountM = rsDB("asiCountM")
		orgAsiCountF = rsDB("asiCountF")
		orgAsiCountU = rsDB("asiCountU")
		orgOasiCount = rsDB("oasiCount")
		orgAspAsiCount = rsDB("aspAsiCount")
		orgAspAsiCountM = rsDB("aspAsiCountM")
		orgAspAsiCountF = rsDB("aspAsiCountF")
		orgAspAsiCountU = rsDB("aspAsiCountU")
		orgAspOasiCount = rsDB("aspOasiCount")
		orgAssetCount = rsDB("assetCount")
		orgTaskAssetCount = rsDB("assetTaskCount")
		orgPosAssetCount = rsDB("assetPosCount")
		orgAsi360Count = rsDB("asi360Count")
		orgAspAsi360Count = rsDB("aspAsi360Count")
		
		if showInfo then
			Response.Write("<tr><td colspan='" & colSpan & "'>" & chr(10))
			Response.Write("<br><b>Group " & gCode & "</b>")
			Response.Write("<br>ASI Totals: " & asiCount & "/" & orgAsiCount & " | Males: " & asiCountM & "/" & orgAsiCountM & " | Females: " & asiCountF & "/" & orgAsiCountF & " | Undef.: " & asiCountU & "/" & orgAsiCountU )
			Response.Write("<br>A-ASI Totals: " & aspAsiCount & "/" & orgAspAsiCount & " | Males: " & aspAsiCountM & "/" & orgAspAsiCountM & " | Females: " & aspAsiCountF & "/" & orgAspAsiCountF & " | Undef.: " & aspAsiCountU & "/" & orgAspAsiCountU )
			Response.Write("<br>OASI Total: " & oasiCount & "/" & orgOasiCount)
			Response.Write("<br>A-OASI Total: " & aspOasiCount & "/" & orgAspOasiCount)
			Response.Write("<br>ASSET Total: " & assetCount & "/" & orgAssetCount)
			Response.Write("<br>ASSET-T Total: " & assetTaskCount & "/" & orgAssetTaskCount)
			Response.Write("<br>ASSET-P Total: " & assetPosCount & "/" & orgAssetPosCount)
			Response.Write("<br>360 Total: " & asi360Count & "/" & orgAsi360Count)
			Response.Write("<br>A-360 Total: " & aspAsi360Count & "/" & orgAspAsi360Count)
			Response.Write("<br>&nbsp;")
			Response.Write("</td></tr>" & chr(10))
		end if
		
		rsDB("asiCount") = asiCount
		rsDB("asiCountM") = asiCountM
		rsDB("asiCountF") = asiCountF
		rsDB("asiCountU") = asiCountU
		rsDB("oasiCount") = oasiCount
		rsDB("aspAsiCount") = aspAsiCount
		rsDB("aspAsiCountM") = aspAsiCountM
		rsDB("aspAsiCountF") = aspAsiCountF
		rsDB("aspAsiCountU") = aspAsiCountU
		rsDB("aspOasiCount") = aspOasiCount
		rsDB("assetCount") = assetCount
		rsDB("assetTaskCount") = assetTaskCount
		rsDB("assetPosCount") = assetPosCount
		rsDB("asi360Count") = asi360Count
		rsDB("asi360CountM") = asi360CountM
		rsDB("asi360CountF") = asi360CountF
		rsDB("asi360CountU") = asi360CountU
		rsDB("aspAsi360Count") = aspAsi360Count
		rsDB("aspAsi360CountM") = aspAsi360CountM
		rsDB("aspAsi360CountF") = aspAsi360CountF
		rsDB("aspAsi360CountU") = aspAsi360CountU
		rsDB.update
	end sub
	
%>