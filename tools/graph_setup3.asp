<%
'	Ver 3.2 2/20/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true

'	This page is created as an A-variable which allows these functions:
'	1)	Page create through the autoCreate server scheduled task:
'		(page data assembled and emailed automatically)
'	2)	Page viewed by administrator:
'		(page data assembled and displayed with search and email options)
'	3)	Page emailed by administrator:
'		(page data assembled, extra text added, emailed and then display page with status message and search and email options)

	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")
	gcode = Request.QueryString("gc")
	if gcode = "" or gcode = 0 then
		if Request.Form("gc") <> "" then gcode = Request.Form("gc")
	end if
	if gcode = "" or gcode = 0 then gcode = session("memberGroupCode")
	
	imageUrl = "../" ' local web
	if session("onWeb") then
		imageUrl = "//" & application("domainName") & "/"
		URLArray = Split(Request.ServerVariables("URL"), "/")
	end if
	
	maxEmails = 5

%>
	<!--#include virtual='/ssi/dbconn.asp'-->
<%
	
	ID = Request.QueryString("ID") ' request for a single record 13R,13O,13A, or 13C
'	if ID = "" or not isNumeric(ID) then Response.Redirect("../admin/inventory.asp?msgCode=1&search=hold")
'if session("memberid")=847 then response.write "<br>id: " & id:response.end 'jwdel
	PGRAPH = Request.QueryString("PGRAPH") '99=From PHP -> createPolarGraph.PHP
	PGRAPH = 99 'JWTEMP
	cpGraphColor = Request.Form("cpGraphColor") & ""
	if cpGraphColor = "" then cpGraphColor = Request.QueryString("cpGraphColor") & ""
	cpColorChange = Request.Form("cpColorChange")
	
	dim rsDB, rsDB2, SQL
	if cpColorChange = "1" and session("memberID") > 0 then
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object
		Set rsDB2 = Server.CreateObject("ADODB.Recordset")' create recordset object
		SQL = "SELECT cpGraphColor from admin.cpColorSettings where cpID=" & session("memberID")
		rsDB.Open SQL, adminConn,0,1
		if not rsDB.BOF and not rsDB.EOF then ' record found
			SQL = "update admin.cpColorSettings set cpGraphColor='" & cpGraphColor & "' where cpID=" & session("memberID")
			rsDB2.Open SQL,adminConn,1,3
		else
			SQL = "insert into admin.cpColorSettings (cpID, cpGraphColor) values (" & session("memberID") & ",'" & cpGraphColor & "')"
			rsDB2.Open SQL,adminConn,1,3
		end if
		rsDB.close
		Set rsDB = Nothing
		Set rsDB2 = Nothing
	elseif cpColorChange <> "1" then
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object
		SQL = "SELECT TOP 1 cpGraphColor from admin.cpColorSettings where cpID=" & session("memberID")
		rsDB.Open SQL, adminConn,0,1
		if not rsDB.BOF and not rsDB.EOF then ' record found
			cpGraphColor = rsDB("cpGraphColor") & ""
		end if
		rsDB.close
		Set rsDB = Nothing
	end if

'if session("memberid")=847 then response.write "<br>id: " & id 'jwdel
	
	if not(session("adminAccess")) then
		if ID="" or not isNumeric(ID) then 'jw
			'skip this 'jw
			'personalPrivacy = true 'jw
		else 'jw
			set rsDB = Server.CreateObject("ADODB.Recordset")
			privID=ID
			if right(id,2)="TA" then privID=left(ID,(len(ID)-2))
			if right(id,2)="PA" then privID=left(ID,(len(ID)-2))
			if privID=ID and right(ID,1)="A" then privID=left(ID,(len(ID)-1))
			SQL = "select personalPrivacy from instruments.contact where id=" & privID
			rsDB.Open SQL, instConn, 0,1
			if not rsDB.EOF and not rsDB.BOF then
				personalPrivacy = rsDB("personalPrivacy")
			else
				personalPrivacy = false
			end if
			set rsDB = Nothing

			'setup correctly for group evaluator composite from CP
			if personalPrivacy = true then
				if Request.QueryString("ng") <> "" and isNumeric(Request.QueryString("ng")) then
					personalPrivacy = false 'ok to output composite
				end if
			end if
		end if 'jw
	else
		personalPrivacy = false
	end if
	
	if not personalPrivacy then
		
		autoCreate = false ' use true for testing
		select case task
			case "auto"
				autoCreate = true
				
			case "current" ' current graph requested
				autoCreate = true
			'	check for email address
				
			case else ' verify admin logged in
				if not session("memberAccess") and not session("passAccess") then Response.Write("<br>Access not allowed")
'jw				if not session("memberAccess") and not session("passAccess") then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
			'	if not validateAccess(ID) then ' no admin or member clearance, look for individual
	'		'		look for logged in participant
			'		if session("resultsAccess") then ' participant logged in
	'		'			Verify ID is for this participant				
			'			if ID <> session("asiID") then response.redirect("../messages.asp?msgCode=3&task=logout")
			'			else ' no participant logged in
			'				response.redirect("../messages.asp?msgCode=3&task=logout")
			'		end if
			'	end if

		end select
		
	'	if not session("passAccess") then Response.Redirect("../admin/login.asp?task=logout")
	'	if not session("memberAccess") and not session("passAccess") then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
	end if
%>

	<!--#include virtual='/ssi/functions_extras.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->
		
	<!--#include virtual='/ssi/display_style_scores.asp'-->

	<!--#include virtual='/ssi/graph.asp'-->
	
<%
	if not personalPrivacy then

	'	+++++	Define page vars
		frameName = "graph_setup"
		tableWidth = 700
		colspan = 2
		
		emailTableWidth = tableWidth
		emailColSpan = colspan
		
		pageTitle = "Graph"

		set rsDB = Server.CreateObject("ADODB.Recordset")	
		
		sub noRecords(idNum) ' error, redirect
			set rsDB = nothing
			if session("passAccess") then Response.Redirect("../kb/menu_inventory.asp?msgCode=1&search=hold")
			'response.write("<br><b>idNum=" & idNum & "</b>") 'jwtest
		end sub
		
		if ID <> "" and not isNumeric(ID) then ' look for group composites
	'		separate group code from type
			parseGroupCode = ""
			parseLblVersion = ""
			for c = 1 to len(ID)
				if isNumeric(mid(ID,c,1)) and mid(ID,c,1) <> "" then
					parseGroupCode = parseGroupCode & mid(ID,c,1)
					else
						parseLblVersion = parseLblVersion & uCase(mid(ID,c,1))
				end if
			next
			if parseLblVersion <> "C" and parseLblVersion <> "A" and parseLblVersion <> "TA" and parseLblVersion <> "PA" then Response.redirect("../" & application("graphFolder") & "/graph_setup.asp?lbl=13" & parseLblVersion & "&ng=" & parseGroupCode ) ' create an overlay

		end if
		
		if ID <> "" and isNumeric(ID) and session("passAccess") then ' ID passed in through ASI Admin system
			session("menuIdNum") = ID ' Put ID in nav menu search field
			onLoadMenu = "parent.nav.document.menuIdNum.searchText.value='" & ID & "';"
		end if
		
	'	+++++	Common html blocks
		iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
		iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"
			
	'	+++++++++++ get record1 data ++++++++++
		if ID <> "" then ' a single 13R,13O,13A, or 13C : ASI ID# from admin link URL
	'		if not session("passAccess") then call noRecords(1) ' ID only from admin

			select case lCase(right(ID,1))
				case "c" ' database composite
				
					IDcustom = true
					compositeID = left(ID,(len(ID)-1))
					if not isNumeric(compositeID) then call noRecords(2)
					
	'				StanDev table used ??? not sure 2/2/7
					SQL = "SELECT composites.*, stanDev.* FROM composites INNER JOIN stanDev ON stanDev.compositeID = composites.compositeID WHERE lblVersion='13C' AND composites.compositeID=" & compositeID
	'				Response.Write("<br>SQL=" & SQL )
					rsDB.Open SQL,comConn,0,1
					if rsDB.BOF and rsDB.EOF then ' no record found
						rsDB.Close
						call noRecords(3)
					end if

					lblVersion = "13C" ' rsDB("lblVersion") ' 13C
					groupCode = rsDB("groupCode")
					title = rsDB("title")
					buildText = rsDB("buildText")
					rCount = rsDB("comCount")
					'rCount=11 'jwdel
					
					call getScores() '../ssi/display_style_scores.asp
					scores(1,0) = formatNumber(scores(1,0),2) ' cMean
					avgAge = roundOne(rsDB("avgAge"))
					avgEdu = roundOne(rsDB("avgEdu"))

	'				Standard dev info, calculated from criteria data set when composite initially created.
					showSD = true
					for c = 1 to 9 ' set 2nd number display to standard deviation scores
						scores(2,c) = "<font color='#996600'>(" & roundOne(rsDB("sdStyle" & c)) & ")"
					next
					scores(2,0) = "<font color='#996600'>(" & roundOne(rsDB("sdcMean")) & ")" ' cMean
					sdAge = roundOne(rsDB("sdAge"))
					sdEdu = roundOne(rsDB("sdEdu"))
					
					printLinkUrl = "?passLevel=dbCompResults&view=true&ID=" & compositeID' & "&lastName=" & server.URLEncode(lastName) 
					rsDB.Close
						
				case "a" ' ASSET
					IDasset = true
					assetID=ID
					if right(id,2)="TA" then assetID=left(ID,(len(ID)-2))
					if right(id,2)="PA" then assetID=left(ID,(len(ID)-2))
					if assetID=ID and right(ID,1)="A" then assetID=left(ID,(len(ID)-1))
					if not isNumeric(assetID) then call noRecords(4)
					
'if session("memberid")=847 then response.write "<br>idx: " & id & ", " & assetID 'jwdel
					SQL = "SELECT contact.*, style1, style2, style3, style4, style5, style6, style7, style8, style9, cMean, zip, city, state FROM asset.contact INNER JOIN asset.userInfo ON contact.ID = userInfo.ID WHERE (contact.ID = " & assetID & ")"
					'if not session("passAccess") then SQL = SQL & " AND groupCode=" & session("memberGroupCode")
					if not session("passAccess") then SQL = SQL & " AND groupCode=" & gcode
					
					'Response.Write("<br>SQL=" & SQL ) 'jwdel
					rsDB.Open SQL, assetConn, 0,1
					if rsDB.BOF and rsDB.EOF then ' no record found
						rsDB.Close
						call noRecords(5)
					end if

					if lCase(right(ID,2)) = "TA" then
						lblVersion = "13TA"
					elseif lCase(right(ID,2)) = "PA" then
						lblVersion = "13PA"
					else
						lblVersion = "13A"
					end if
					groupCode = rsDB("groupCode")
					firstName = rsDB("firstName")
					lastName = rsDB("lastName")
						
					full_name = firstName & " " & lastName
					if full_name = " " then full_name = "Name unknown"
					
					call getScores()'../ssi/display_style_scores.asp	
					scores(1,0) = formatNumber(scores(1,0),2) ' cMean
								
					showSD = false
					
					if isNull(lastName) then lastName = ""
					printLinkUrl = "?passLevel=assetResults&view=true&ID=" & assetID & "&lastName=" & server.URLEncode(lastName) 
					rsDB.Close
					
				case else ' 13R,13O
					if not isNumeric(ID) then call noRecords(6)
						
					SQL = "SELECT contact.*, style1, style2, style3, style4, style5, style6, style7, style8, style9, cMean, zip, city, state, demog.sex, demog.age, demog.completed_education FROM (instruments.contact INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID) INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE (contact.ID = " & ID & ")"
					'if not session("passAccess") then SQL = SQL & " AND groupCode=" & session("memberGroupCode")
					if not session("passAccess") then SQL = SQL & " AND groupCode=" & gcode
					
			'		if not session("adminAccess") then SQL = SQL & " AND groupCode=" & session("groupCode")
	'				Response.Write("<br>SQL=" & SQL )
					rsDB.Open SQL, instConn, 0,1
					if rsDB.BOF and rsDB.EOF then ' no record found
						rsDB.Close
						call noRecords(7)
						lblVersion = ""
						'if not session("passAccess") then groupCode=session("memberGroupCode") else groupCode=0
						if not session("passAccess") then groupCode=gcode else groupCode=0
						
						firstName = ""
						lastName = ""
					else
						lblVersion = (rsDB("lblVersion") & "")
						groupCode = rsDB("groupCode")
						firstName = rsDB("firstName")
						lastName = rsDB("lastName")
						
						full_name = firstName & " " & lastName
						if full_name = " " then full_name = "Name unknown"
						
						sexHtml = "U"
						if rsDB("sex") = 1 then sexHtml = "M" ' 1=male
						if rsDB("sex") = 2 then sexHtml = "F" ' 2=Female
						age = rsDB("age")
						edu = rsDB("completed_education")
						
						call getScores()'../ssi/display_style_scores.asp	
						scores(1,0) = formatNumber(scores(1,0),2) ' cMean
						
						if isNull(lastName) then lastName = ""
						printLinkUrl = "?passLevel=results&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName)
						rsDB.Close
					end if
					
			end select		
			
		else ' look for 13EG,13EM,13EF,13G,13M,13F,13GO,13MO,13FO (special case 13MF & 13MFO)
'			Verify groupCode, either session("memberGroupCode") or Request.QueryString("ng") must be set
			if Request.QueryString("ng") <> "" then newGroupCode = Request.QueryString("ng") ' request coming from Admin
			
			if newGroupCode <> "" and isNumeric(newGroupCode) then ' new group code exists
				groupCode = newGroupCode ' admin only
				'don't need to check if admin access since security already checked above
'				if not session("passAccess") then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")

				else ' no new group code, use session var, member access
					if not session("memberAccess") then call noRecords(8)
					'groupCode = session("memberGroupCode")
					groupCode = gcode
'					Validate this member can access this record
'					if not validateLeader(session("memberID"),groupCode,0) then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
			end if
			if groupCode = "" or not isNumeric(groupCode) then call noRecords(9)
			
'			Verify lblVersion
			if Request.QueryString("lbl") <> "" then lblVersion = Request.QueryString("lbl") ' request coming from resource center or admin
			if lblVersion = "" or left(lblVersion,2) <> "13" then call noRecords(10) ' not valid
			printLinkUrl = "?passLevel=results&view=true&ID=0&gc=" & groupCode & "&lbl=" & lblVersion
		end if ' ID <> "" 

	'	ID or lblVersion & groupCode set at this point

	'	Default graph colors and showName
		graphColor = application("graphColorDefault")
	'	graphOverlayColor = application("graphColorComposite")
		showName = false ' do not display participant personal info, will be set by graph.asp
		brushStyle = 0 ' solid
	'	brushStyle2 = 0 ' solid

		subAdminID = 0
		if session("passAccess") then subAdminID = session("adminID")
		SQL = "SELECT settings.graphColor, settings.graphOverlayColor, settings.showName FROM admin.settings WHERE ID = " & subAdminID
		rsDB.Open SQL, adminConn,0,1
		if not rsDB.BOF and not rsDB.EOF then ' record found
	'		if not isNull(rsDB("graphColor")) then graphColor = rsDB("graphColor")
	'		if not isNull(rsDB("graphOverlayColor")) then graphOverlayColor = rsDB("graphOverlayColor")
			showName = rsDB("showName")
		end if
		rsDB.Close

		if not(session("adminAccess")) then showName = false 'jw
		select case lblVersion
			case "13R"
				graphVersion = "Individual Inventory (ASI)"
				if showName then graphVersion = full_name & "<br>" & graphVersion
				graphColor = application("graphColorDefault")
				if sexHtml = "M" then graphColor = application("graphColorAsiM")
				if sexHtml = "F" then graphColor = application("graphColorAsiF")
				
			case "13AR"
				graphVersion = "Aspirational Individual Inventory (A-ASI)"
				if showName then graphVersion = full_name & "<br>" & graphVersion
				graphColor = application("graphColorDefault")
				if sexHtml = "M" then graphColor = application("graphColorAsiM")
				if sexHtml = "F" then graphColor = application("graphColorAsiF")
				
			case "13O"
				graphVersion = "Organizational Inventory (OASI)"
				if showName then graphVersion = full_name & "<br>" & graphVersion
				graphColor = application("graphColorDefault")
				if sexHtml = "M" then graphColor = application("graphColorOasiM")
				if sexHtml = "F" then graphColor = application("graphColorOasiF")
				
			case "13AO"
				graphVersion = "Aspirational Organizational Inventory (A-OASI)"
				if showName then graphVersion = full_name & "<br>" & graphVersion
				graphColor = application("graphColorDefault")
				if sexHtml = "M" then graphColor = application("graphColorOasiM")
				if sexHtml = "F" then graphColor = application("graphColorOasiF")
				
			case "13EG"
				graphVersion = "Evaluation Group Composite graph (360&deg; ASI)"
				if ID = "" then extraWhereSql = " AND (lblVersion='13EM' OR lblVersion='13EF')" ' calculate composite
				graphColor = application("graphColor360")
				
			case "13AEG"
				graphVersion = "Aspirational Evaluation Group Composite graph (A-360&deg; ASI)"
				if ID = "" then extraWhereSql = " AND (lblVersion='13AEM' OR lblVersion='13AEF')" ' calculate composite
				graphColor = application("graphColor360")
				
			case "13EM"
				graphVersion = "Male Evaluation Composite graph (360&deg; ASI)"
				if ID = "" then
					extraWhereSql = " AND ((lblVersion='13EM' OR lblVersion='13EF') AND sex=1)" ' calculate composite
					else ' ID SET
						graphVersion = "Male Evaluation Inventory (360&deg; ASI)"
						if showName then graphVersion = full_name & "<br>" & graphVersion			
				end if
				graphColor = application("graphColor360M")
				
			case "13AEM"
				graphVersion = "Aspirational Male Evaluation Composite graph (A-360&deg; ASI)"
				if ID = "" then
					extraWhereSql = " AND ((lblVersion='13AEM' OR lblVersion='13AEF') AND sex=1)" ' calculate composite
					else ' ID SET
						graphVersion = "Aspirational Male Evaluation Inventory (A-360&deg; ASI)"
						if showName then graphVersion = full_name & "<br>" & graphVersion			
				end if
				graphColor = application("graphColor360M")
				
			case "13EF"
				graphVersion = "Female Evaluation Composite graph (360&deg; ASI)"
				if ID = "" then
					extraWhereSql = " AND ((lblVersion='13EM' OR lblVersion='13EF') AND sex=2)" ' calculate composite
					else ' ID SET
						graphVersion = "Female Evaluation Inventory (360&deg; ASI)"
						if showName then graphVersion = full_name & "<br>" & graphVersion				
				end if
				graphColor = application("graphColor360F")
				
			case "13AEF"
				graphVersion = "Aspirational Female Evaluation Composite graph (A-360&deg; ASI)"
				if ID = "" then
					extraWhereSql = " AND ((lblVersion='13AEM' OR lblVersion='13AEF') AND sex=2)" ' calculate composite
					else ' ID SET
						graphVersion = "Aspirational Female Evaluation Inventory (A-360&deg; ASI)"
						if showName then graphVersion = full_name & "<br>" & graphVersion				
				end if
				graphColor = application("graphColor360F")
			
			case "13EMF" ' special case
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13EM&comlbl=13EF" & "&cpGraphColor=" & cpGraphColor) ' create an overlay
			
			case "13AEMF" ' special case
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13AEM&comlbl=13AEF" & "&cpGraphColor=" & cpGraphColor) ' create an overlay

			case "13G"
				graphVersion = "Group Composite graph (ASI)"
				extraWhereSql = " AND lblVersion='13R'" ' calculate composite
				graphColor = application("graphColorAsiComp") ' graphColor = "cccccc"

			case "13AG"
				graphVersion = "Aspirational Group Composite graph (A-ASI)"
				extraWhereSql = " AND lblVersion='13AR'" ' calculate composite
				graphColor = application("graphColorAsiComp") ' graphColor = "cccccc"
			
			case "13M"
				graphVersion = "Male Composite graph (ASI)"
				extraWhereSql = " AND lblVersion='13R' AND sex=1" ' calculate composite
				graphColor = application("graphColorAsiComp")
				graphColor2 = application("graphColorAsiM")
				brushStyle = 4
			
			case "13AM"
				graphVersion = "Aspirational Male Composite graph (A-ASI)"
				extraWhereSql = " AND lblVersion='13AR' AND sex=1" ' calculate composite
				graphColor = application("graphColorAsiComp")
				graphColor2 = application("graphColorAsiM")
				brushStyle = 4
			
			case "13F"
				graphVersion = "Female Composite graph (ASI)"
				extraWhereSql = " AND lblVersion='13R' AND sex=2" ' calculate composite
				graphColor = application("graphColorAsiComp")
				graphColor2 = application("graphColorAsiF")
				brushStyle = 4
			
			case "13AF"
				graphVersion = "Aspirational Female Composite graph (A-ASI)"
				extraWhereSql = " AND lblVersion='13AR' AND sex=2" ' calculate composite
				graphColor = application("graphColorAsiComp")
				graphColor2 = application("graphColorAsiF")
				brushStyle = 4
			
			case "13MF" ' special case
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13M&comlbl=13F" & "&cpGraphColor=" & cpGraphColor) ' create an overlay
			
			case "13AMF" ' special case
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13M&comlbl=13AF" & "&cpGraphColor=" & cpGraphColor) ' create an overlay
				
			case "13GO"
				graphVersion = "Group Composite graph (OASI)"
				extraWhereSql = " AND lblVersion='13O'" ' calculate composite
				graphColor = application("graphColorOasiComp")
				
			case "13AGO"
				graphVersion = "Aspirational Group Composite graph (A-OASI)"
				extraWhereSql = " AND lblVersion='13AO'" ' calculate composite
				graphColor = application("graphColorOasiComp")
			
			case "13MO"
				graphVersion = "Male Composite graph (OASI)"
				extraWhereSql = " AND lblVersion='13O' AND sex=1" ' calculate composite
				graphColor = application("graphColorOasiComp")
				graphColor2 = application("graphColorAsiM")
				brushStyle = 4
			
			case "13AMO"
				graphVersion = "Aspirational Male Composite graph (A-OASI)"
				extraWhereSql = " AND lblVersion='13AO' AND sex=1" ' calculate composite
				graphColor = application("graphColorOasiComp")
				graphColor2 = application("graphColorAsiM")
				brushStyle = 4
		
			case "13FO"
				graphVersion = "Female Composite graph (OASI)"
				extraWhereSql = " AND lblVersion='13O' AND sex=2" ' calculate composite
				graphColor = application("graphColorOasiComp")
				graphColor2 = application("graphColorAsiF")
				brushStyle = 4
		
			case "13AFO"
				graphVersion = "Aspirational Female Composite graph (A-OASI)"
				extraWhereSql = " AND lblVersion='13AO' AND sex=2" ' calculate composite
				graphColor = application("graphColorOasiComp")
				graphColor2 = application("graphColorAsiF")
				brushStyle = 4
			
			case "13MFO" ' special case
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13MO&comlbl=13FO" & "&cpGraphColor=" & cpGraphColor) ' create an overlay
			
			case "13AMFO" ' special case
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13AMO&comlbl=13AFO" & "&cpGraphColor=" & cpGraphColor) ' create an overlay
				
			case "13C"
				graphVersion = "Database Composite"
				if showName then graphVersion = "Database Composite ID# " & ID & "<br>" & title
				graphColor = application("graphColorComposite")
				
			case "13AC"
				graphVersion = "Aspirational Database Composite"
				if showName then graphVersion = "Database Composite ID# " & ID & "<br>" & title
				graphColor = application("graphColorComposite")
			
			case "13CM" ' special case DB Composite / males overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13M&comID=" & Request.QueryString("subID") & "&cpGraphColor=" & cpGraphColor) ' create an overlay
			
			case "13ACM" ' special case DB Composite / males overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13AM&comID=" & Request.QueryString("subID") & "&cpGraphColor=" & cpGraphColor) ' create an overlay
				
			case "13CF" ' special case DB Composite / females overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13F&comID=" & Request.QueryString("subID") & "&cpGraphColor=" & cpGraphColor) ' create an overlay
				
			case "13ACF" ' special case DB Composite / females overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13AF&comID=" & Request.QueryString("subID") & "&cpGraphColor=" & cpGraphColor) ' create an overlay
			
			case "13A"
				graphVersion = "Situational Inventory (ASSET)"
				if showName then graphVersion = full_name & "<br>" & graphVersion
				graphColor = application("graphColorAsset")
			
			case "13TA"
				graphVersion = "Situational Inventory (Asset-T)"
				if showName then graphVersion = full_name & "<br>" & graphVersion
				graphColor = application("graphColorAsset")
			
			case "13PA"
				graphVersion = "Situational Inventory (Asset-P)"
				if showName then graphVersion = full_name & "<br>" & graphVersion
				graphColor = application("graphColorAsset")
			
			case "13SAM" ' special case ASSET / males overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13M&comID=" & Request.QueryString("subID") & "&cpGraphColor=" & cpGraphColor) ' create an overlay
				
			case "13SAF" ' special case ASSET / females overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13F&comID=" & Request.QueryString("subID") & "&cpGraphColor=" & cpGraphColor) ' create an overlay	
				
			case "13ROO" ' special case ASI / OASI overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13G&comlbl=13GO" & "&cpGraphColor=" & cpGraphColor) ' create an overlay
				
			case "13AROO" ' special case ASI / OASI overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13AG&comlbl=13AGO" & "&cpGraphColor=" & cpGraphColor) ' create an overlay
			
			case "13MOO" ' special case OASI / males overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13M&comlbl=13GO" & "&cpGraphColor=" & cpGraphColor) ' create an overlay
			
			case "13AMOO" ' special case OASI / males overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13AM&comlbl=13AGO" & "&cpGraphColor=" & cpGraphColor) ' create an overlay
			
			case "13FOO" ' special case OASI / females overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13F&comlbl=13GO" & "&cpGraphColor=" & cpGraphColor) ' create an overlay
			
			case "13AFOO" ' special case OASI / females overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13AF&comlbl=13AGO" & "&cpGraphColor=" & cpGraphColor) ' create an overlay
				
			case else
				 call noRecords(11) ' invalid lblVersion
				 
		end select
		if not isNull(cpGraphColor) and cpGraphColor <> "" then graphColor=cpGraphColor
		
	'	+++++	Calculate group composite and populate scores(,) array
		if ID = "" then ' 13EG,13EM,13EF,13G,13M,13F,13GO,13MO,13FO (special case 13MF & 13MFO)
			select case lblVersion
				case "13EG","13EM","13EF","13G","13M","13F","13GO","13MO","13FO" , "13AEG","13AEM","13AEF","13AG","13AM","13AF","13AGO","13AMO","13AFO"
				
					'Create gender counts, composite and StanDev at the same time
					subSql = getCompositeSql(extraWhereSql,groupCode) ' display_style_scores
							
					rCount = 0
					genderM = 0
					genderF = 0
					genderU = 0
					rsDB.Open subSql,instConn,1,1
					if rsDB.BOF and rsDB.EOF then ' no record found
						rsDB.Close
						call noRecords(12)
					end if
			
					rCount = rsDB("rCount") ' count(demog.ID) AS rCount
					genderM = rsDB("genderM") ' male gender count
					genderF = rsDB("genderF") ' female gender count
					genderU = rsDB("genderU") ' unknown gender count
									
					call getScores()'../ssi/display_style_scores.asp
					if isNumeric(scores(1,0)) then scores(1,0) = formatNumber(scores(1,0),2) ' cMean
					
					avgAge = roundOne(rsDB("avgAge"))
					avgEdu = roundOne(rsDB("avgEdu"))
						
	'				SDev = square root of[ (sum of Xsquared -((sum of X)*(sum of X)/N))/ (N-1)) ]
					showSD = true
					sdAge = roundOne(rsDB("sdAge"))
					sdEdu = roundOne(rsDB("sdEdu"))
						
					for c = 1 to 9 ' set 2nd number display to standard deviation scores
						scores(2,c) = "<font color='#996600'>(" & roundOne(rsDB("sdStyle" & c)) & ")"
					next
					scores(2,0) = "<font color='#996600'>(" & roundOne(rsDB("sdcMean")) & ")"

					rsDB.Close
				
				case else '	13R,13O,13A, or 13C
					showSD = false
					call noRecords(13) ' not valid
					
			end select	
		end if ' ID = ""
		
		set rsDB = nothing	
		
		graphTitle = graphVersion
		select case lblVersion
			case "13R","13O","13A","13TA","13PA" , "13AR","13AO"
				graphTitle = graphVersion & " : Group " & groupCode & " : ID# " & ID
			
			case "13EG","13EM","13EF","13G","13M","13F","13GO","13MO","13FO" , "13AEG","13AEM","13AEF","13AG","13AM","13AF","13AGO","13AMO","13AFO"
				graphTitle = "Group " & groupCode & " " & graphVersion
		end select
		
		pageTitle = graphTitle
		
	'	Email report form fields
		formSubmitted = checkNull(Request.Form("formSubmitted"),"t/f") ' functions_formatting
		defaultSingleEmailSubject = replace("ASI: " & graphVersion & " : Group " & groupCode ,"<br>"," ")' " & groupCode & " activity status"' & application("domainName")
		singleEmailSubject = defaultSingleEmailSubject
		singleEmail = leaderEmail
		if formSubmitted then ' get form fields
			singleEmail = checkNull(Request.Form("singleEmail"),"memo")
			singleEmailSubject = checkNull(Request.Form("singleEmailSubject"),"memo")
			singleEmailBody = checkNull(Request.Form("singleEmailBody"),"memo")
			if isNull(singleEmailSubject) or singleEmailSubject = "" then singleEmailSubject = defaultSingleEmailSubject
			
			emailReport = checkNull(Request.Form("emailReport"),"t/f") ' functions_formatting
		end if ' emailReport

	'	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	else
		onLoadMenu = ""
	end if
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<!-- jQuery (necessary for Bootstrap's JavaScript plugins) -->
<script src="/Scripts/jquery/js/jquery-1.11.3.min.js"></script>

<!-- Bootstrap -->
<link href="/Scripts/bootstrap/css/bootstrap.min.css" rel="stylesheet">
<!-- Bootstrap theme -->
<script src="/Scripts/bootstrap/js/bootstrap.min.js"></script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}

body{
	background-color: #fff;
	padding-top:70px;
	}
.navbar-brand{
	padding-top:5px;
	padding-bottom:5px;
}
</style>

</head>

<body onLoad="<%=onLoadMenu%>">

<%

if Request.QueryString("type") = "print" then
%>
<!--#include virtual='/ssi/banner_admin.asp'-->

<%
else
%>
<nav class="navbar navbar-default navbar-fixed-top">
  <div class="container-fluid">
    <!-- Brand and toggle get grouped for better mobile display -->
    <div class="navbar-header">
      <button type="button" class="navbar-toggle collapsed" data-toggle="collapse" data-target="#bs-example-navbar-collapse-1" aria-expanded="false">
        <span class="sr-only">Toggle navigation</span>
        <span class="icon-bar"></span>
        <span class="icon-bar"></span>
        <span class="icon-bar"></span>
      </button>
      <a class="navbar-brand" href="#"><img src="/images/logo_cli_gradient.jpg" style="height:40px; width:auto;"></a>
    </div>

    <!-- Collect the nav links, forms, and other content for toggling -->
    <div class="collapse navbar-collapse" id="bs-example-navbar-collapse-1">

		<div class="btn-group navbar-left" role="group" aria-label="...">
			<p class="navbar-text">Polar Graph for <%=full_name%>, ID: <%=ID%></p>
		</div>
		<div class="btn-group navbar-right" role="group" aria-label="...">
        	<button type="button" class="btn btn-primary navbar-btn" aria-label="Left Align" id="btnPrintPolar">
        		<span class="glyphicon glyphicon-print" aria-hidden="true"></span> Print
        	</button>
        	<!--<button type="button" class="btn btn-primary navbar-btn" aria-label="Left Align" id="btnEmailPolar" data-toggle="modal" data-target="#myModal">
        		<span class="glyphicon glyphicon-envelope" aria-hidden="true"></span> Email
        	</button>-->

      </div>
    </div><!-- /.navbar-collapse -->
  </div><!-- /.container-fluid -->
</nav>
<%
end if


%>

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td colspan="<%=colspan%>">
<%
	if not personalPrivacy then
	'	+++++	Set up html block html
		reportPageTitle = "" ' not used
		autoEmailSubject = defaultSingleEmailSubject ' application("companyInitials") & " group " & groupCode & " graph"
		completeReportPage = "" ' reset.  Will contain all report data in html form
		block1Data = "" ' graph image
		block2Data = "" ' scores info
		block3Data = "" ' graph info

	'	++++++++++++++++++++++++++++++++++++++++
	'	+++++	Create block1Data, graph image
	'	Create graph and get graphName
		if PGRAPH=99 then
			'graphImgTag = createPolarGraphImgTag(graphColor,graphColor,brushStyle,"large","t")
'			ljust=""
'			for c=1 to 12
'				ljust = ljust & "&nbsp;"
'			next
'			response.write ljust & graphImgTag
			'imagePath = createPolarGraphImgTag(graphColor,graphColor,brushStyle,"large","")
			imagePath = createPolarGraphImgTag3(graphColor,graphColor,brushStyle,"large","",activeLanguage) & "&activeLanguage=" & activeLanguage & ""
			newGraphURL=imagePath
			graphName="Graph Image"
			'newGraphURL = //" & Application("domainName") & "/results/graphs/asi_g_imih.gif
			'imagePath=D:\inetpub\ConnectiveLeadership\results\graphs\asi_g_imih.gif
			'graphName=asi_g_imih.gif	
			legendUrl = "//" & Application("domainName") & "/tools/createPolarGraph.php?type=legend&color=" & graphColor & """"
			legendPath = legendUrl
		else
			set Image = Server.CreateObject("AspImage.Image") ' Set Image here, not in function because the AspImage object can only be created once
			graphName = createGraph(graphColor,graphColor2,brushStyle,"large") ' ssi/graph.asp, draws and saves graph then returns the graph name
			set Image = nothing
		'	graphName used by sendEmailImage() also
		'	Add graph to html or embed for email
			newGraphUrl = imageUrl & "results/graphs/" & graphName
			imagePath = server.MapPath("/results/graphs") & "\" & graphName ' used in sendEmailImage
		'	Response.Write ("<br>imagePath=" & imagePath)
		end if
		
		dim imageArray(1,1) ' image + 1 legend images
		imageArray(0,0) = imagePath
		imageArray(0,1) = graphName
		
		if PGRAPH=99 then
			block1Data = "<tr><td align='center'><img src='<!--replaceUrl-->' border='0'</td></tr>"
			block1Data = getBlockHtmlOpenTable(emailTableWidth,"") & block1Data & getBlockHtmlCloseTable()' & "&nbsp;"

			block1DataEmbed = replace(block1Data,"<!--replaceUrl-->",imagePathMed) ' Prepare graph to be embedded in an email
			block1Data = replace(block1Data,"<!--replaceUrl-->",newGraphUrl) ' prepare graph for html
		else
			block1Data = "<tr><td align='center'><img src='<!--replaceUrl-->' border='0'></td></tr>"
			block1Data = getBlockHtmlOpenTable(emailTableWidth,"") & block1Data & getBlockHtmlCloseTable()' & "&nbsp;"

			block1DataEmbed = replace(block1Data,"<!--replaceUrl-->",graphName) ' Prepare graph to be embedded in an email
			block1Data = replace(block1Data,"<!--replaceUrl-->",newGraphUrl) ' prepare graph for html
		end if
		
	'	+++++	Create block2Data, scores info
		call sortScores() '../ssi/display_style_scores.asp
	'	Adjust text for light grey done in ssi/graph.asp
		block2Data = displayScores(570) '../ssi/display_style_scores.asp
	'	Response.Write(block2Data)

		dim colorGraph
		colorGraph = "<!--emr&nbsp;&nbsp;<b>Graph color:</b>&nbsp;"
		colorGraph = colorGraph & "<select name='graphColor' id='graphColor' class='editFormSelectFieldFormat' onchange='changeGraphColor(this);'>"
		colorGraph = colorGraph & chr(10) & fnGraphColor() & "emr-->"
		
		function recordInfo(lblVersion)
			if not(session("adminAccess")) then showName = false 'jw
			select case lblVersion
				
				case "13R", "13O" , "13AR", "13AO"
					recordInfo = graphVersion
					recordInfo = recordInfo & ": " & sexHtml & age & ": Edu:" & edu
					if not(showName) then recordInfo = recordInfo & ": Group " & groupCode & colorGraph
					if showName then recordInfo = recordInfo & ":&nbsp;<!--emr<a href='../admin/inventory_display.asp?ID=" & ID & "' class='linkMed'>emr-->ID# " & ID & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>emr-->Group " & groupCode & "<!--emr</a>-->" & colorGraph
					
				case "13EG", "13EM", "13EF" , "13AEG", "13AEM", "13AEF"
					recordInfo = graphVersion
					if not(showName) then recordInfo = recordInfo & ": Group " & groupCode & colorGraph
					if showName then recordInfo = recordInfo & ":&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>emr-->Group " & groupCode & "<!--emr</a>emr-->" & colorGraph
					recordInfo = recordInfo & "<table>"
					recordInfo = recordInfo & "<tr><td>" & rCount & " records are in this evaluation composite.</td>"
					recordInfo = recordInfo & "<td>" & replace(space(20)," ","&#160;") & "Male:</td><td align='right'>&nbsp;&nbsp;" & genderM & "</td></tr>"
					recordInfo = recordInfo & "<tr><td>Average Age:&nbsp;" & avgAge & "&nbsp;<font color='#996600'>(" & sdAge & ")</font></td>"
					recordInfo = recordInfo & "<td>" & replace(space(20)," ","&#160;") & "Female:</td><td align='right'>" & genderF & "</td></tr>"
					recordInfo = recordInfo & "<tr><td>Average Education:&nbsp;" & avgEdu & "&nbsp;<font color='#996600'>(" & sdEdu & ")</font></td>"
					recordInfo = recordInfo & "<td>" & replace(space(20)," ","&#160;") & "Unknown:</td><td align='right'>" & genderU & "</td></tr>"
					recordInfo = recordInfo & "</table>"

					'recordInfo = recordInfo & "<br>" & rCount & " records are in this evaluation composite."
					'recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "&nbsp;<font color='#996600'>(" & sdAge & ")</font>"
					'recordInfo = recordInfo & "<br>Average Education:&nbsp;" & avgEdu & "&nbsp;<font color='#996600'>(" & sdEdu & ")</font>"
			'		recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "<br>Average Education:&nbsp;" & avgEdu
					if ID <> "" then ' ID set
						recordInfo = graphVersion
						recordInfo = recordInfo & ": " & sexHtml & age & ": Edu:" & edu
						if not(showName) then recordInfo = recordInfo & ": Group " & groupCode
						if showName then recordInfo = recordInfo & ":&nbsp;<!--emr<a href='../admin/inventory_display.asp?ID=" & ID & "' class='linkMed'>emr-->ID# " & ID & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>emr-->Group " & groupCode & "<!--emr</a>emr-->"
					end if
					
				case "13A"
					recordInfo = graphVersion
					if not(showName) then recordInfo = recordInfo & ": Group " & groupCode & colorGraph
					if showName then recordInfo = recordInfo & ":&nbsp;<!--emr<a href='../admin/asset_edit.asp?ID=" & ID & "' class='linkMed'>emr-->ID# " & ID & "<!--emr</a>emr-->&nbsp;:&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>emr-->Group " & groupCode & "<!--emr</a>emr-->" & colorGraph
					
				case "13TA"
					recordInfo = graphVersion
					if not(showName) then recordInfo = recordInfo & ": Group " & groupCode & colorGraph
					if showName then recordInfo = recordInfo & ":&nbsp;<!--emr<a href='../admin/asset_edit.asp?ID=" & ID & "' class='linkMed'>emr-->ID# " & ID & "<!--emr</a>emr-->&nbsp;:&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>emr-->Group " & groupCode & "<!--emr</a>emr-->" & colorGraph
					
				case "13PA"
					recordInfo = graphVersion
					if not(showName) then recordInfo = recordInfo & ": Group " & groupCode & colorGraph
					if showName then recordInfo = recordInfo & ":&nbsp;<!--emr<a href='../admin/asset_edit.asp?ID=" & ID & "' class='linkMed'>emr-->ID# " & ID & "<!--emr</a>emr-->&nbsp;:&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>emr-->Group " & groupCode & "<!--emr</a>emr-->" & colorGraph
					
				case "13C" ' database composite
					recordInfo = "Database Composite"
					if not(showName) then recordInfo = recordInfo & colorGraph
					if showName then recordInfo = recordInfo & " <!--emr<a href='../admin/composites_db_edit.asp?compositeID=" & ID & "' class='linkMed'>emr-->ID# " & ID & "<!--emr</a>emr-->" & colorGraph
					recordInfo = recordInfo & "<table>"
					recordInfo = recordInfo & "<tr><td>" & rCount & " records are in this composite.</td>"
					recordInfo = recordInfo & "<td>" & replace(space(20)," ","&#160;") & "Male:</td><td align='right'>" & genderM & "</td></tr>"
					recordInfo = recordInfo & "<tr><td>Average Age:&nbsp;" & avgAge & "&nbsp;<font color='#996600'>(" & sdAge & ")</font></td>"
					recordInfo = recordInfo & "<td>" & replace(space(20)," ","&#160;") & "Female:</td><td align='right'>" & genderF & "</td></tr>"
					recordInfo = recordInfo & "<tr><td>Average Education:&nbsp;" & avgEdu & "&nbsp;<font color='#996600'>(" & sdEdu & ")</font></td>"
					recordInfo = recordInfo & "<td>" & replace(space(20)," ","&#160;") & "Unknown:</td><td align='right'>" & genderU & "</td></tr>"
					recordInfo = recordInfo & "</table>"

					'recordInfo = recordInfo & "<br>" & rCount & " records are in this composite."
					'recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "&nbsp;<font color='#996600'>(" & sdAge & ")</font>'
					'recordInfo = recordInfo & "<br>Average Education:&nbsp;" & avgEdu & "&nbsp;<font color='#996600'>(" & sdEdu & ")</font>"
					recordInfo = recordInfo & "<br>" & buildText
				
				case else ' 13G, 13GO, 13F, 13FO, 13M, 13MO
					recordInfo = graphVersion
					if not(showName) then recordInfo = recordInfo & ": Group " & groupCode & colorGraph
					if showName then recordInfo = recordInfo & ": <!--emr<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>emr-->Group " & groupCode & "<!--emr</a>emr-->" & colorGraph
					recordInfo = recordInfo & "<table>"
					recordInfo = recordInfo & "<tr><td>" & rCount & " records are in this group composite.</td>"
					recordInfo = recordInfo & "<td>" & replace(space(20)," ","&#160;") & "Male:</td><td align='right'>" & genderM & "</td></tr>"
					recordInfo = recordInfo & "<tr><td>Average Age:&nbsp;" & avgAge & "&nbsp;<font color='#996600'>(" & sdAge & ")</font></td>"
					recordInfo = recordInfo & "<td>" & replace(space(20)," ","&#160;") & "Female:</td><td align='right'>" & genderF & "</td></tr>"
					recordInfo = recordInfo & "<tr><td>Average Education:&nbsp;" & avgEdu & "&nbsp;<font color='#996600'>(" & sdEdu & ")</font></td>"
					recordInfo = recordInfo & "<td>" & replace(space(20)," ","&#160;") & "Unknown:</td><td align='right'>" & genderU & "</td></tr>"
					recordInfo = recordInfo & "</table>"

					'recordInfo = recordInfo & "<br>" & rCount & " records are in this group composite."
					'recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "&nbsp;<font color='#996600'>(" & sdAge & ")</font>"
					'recordInfo = recordInfo & "<br>Average Education:&nbsp;" & avgEdu & "&nbsp;<font color='#996600'>(" & sdEdu & ")</font>"
			
			end select
		end function

	'	+++++	Create block3Data, graph legend and info
		if PGRAPH=99 then
			'skip this update, already done
		else
			legendUrl = imageUrl & "results/graphs/legend_" & graphName
			legendPath = server.MapPath("/results/graphs") & "\legend_" & graphName
		end if
		
	'	Prepare images to embed in email
		imageArray(1,0) = legendPath
		imageArray(1,1) = "legend_" & graphName
		
		if PGRAPH=99 then
			block3Data = "<tr><td colspan='2'>&nbsp;<br><b>Legend:</b><br><img src='" & getServerImageUrl() & "images/spacer_h1.gif' width='" & emailTableWidth & "' height='2'></td></tr>" & chr(10)
			block3Data = block3Data & "<tr>"
			block3Data = block3Data & "  <td width='70'><img src='<!--replaceUrl-->' border='0' class='imageStyle1'>&nbsp;</td>"
			block3Data = block3Data & "  <td valign='middle'>" & recordInfo(lblVersion) & "</td></tr>"
		'	block3Data = block3Data & "<font color='#" & graphColor & "'>" & recordInfo(lblVersion) & "</font></td></tr>"
			if showSD then block3Data = block3Data & "<tr><td></td><td><small><font color='#996600'>* Numbers in parenthesis are the Standard Deviation</font></small></td></tr>"
			block3Data = getBlockHtmlOpenTable(emailTableWidth,"") & block3Data & getBlockHtmlCloseTable()' & "&nbsp;"

			block3DataEmbed = replace(block3Data,"<!--replaceUrl-->",legendUrl) ' Prepare graph to be embedded in an email
			block3Data = replace(block3Data,"<!--replaceUrl-->",legendUrl) ' prepare graph for html
		else
			block3Data = "<tr><td colspan='2'>&nbsp;<br><b>Legend:</b><br><img src='" & getServerImageUrl() & "images/spacer_h1.gif' width='" & emailTableWidth & "' height='2'></td></tr>" & chr(10)
			block3Data = block3Data & "<tr>"
			block3Data = block3Data & "  <td width='70'><img src='<!--replaceUrl-->' border='0' class='imageStyle1'>&nbsp;</td>"
			block3Data = block3Data & "  <td valign='middle'>" & recordInfo(lblVersion) & "</td></tr>"
		'	block3Data = block3Data & "<font color='#" & graphColor & "'>" & recordInfo(lblVersion) & "</font></td></tr>"
			if showSD then block3Data = block3Data & "<tr><td></td><td><small><font color='#996600'>* Numbers in parenthesis are the Standard Deviation</font></small></td></tr>"
			block3Data = getBlockHtmlOpenTable(emailTableWidth,"") & block3Data & getBlockHtmlCloseTable()' & "&nbsp;"

			block3DataEmbed = replace(block3Data,"<!--replaceUrl-->","legend_" & graphName) ' Prepare graph to be embedded in an email
			block3Data = replace(block3Data,"<!--replaceUrl-->",legendUrl) ' prepare graph for html
		end if
		
	'	+++++++++++++++++++++++++++++++++++++++
	'	+++++	Create report options form html for admin page
		reportFormOpenHtml = "<form method='post' action='" & frameName & ".asp?ID=" & ID & "&ng=" & newGroupCode & "&lbl=" & lblVersion & "' name='reportForm' id='reportForm'>" & chr(10)
		reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='formSubmitted' value='true'>" & chr(10)
		reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='emailReport' value='false'>" & chr(10)
		reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='cpGraphColor' value='" & cpGraphColor & "'>" & chr(10)
		reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='cpColorChange' value='0'>" & chr(10)
		reportFormCloseHtml = "</form>" & chr(10)

	'	+++++	Create email report to an address form html for admin page
		emailFormHtml = makeEmailFormHtml(ID,frameName,emailColSpan,singleEmail,singleEmailSubject,singleEmailBody) ' functions_formatting

	'	+++++++++++++++++++++++++++++
	'	+++++	Create html for all pages
		completeReportPage = block1Data & block2Data & block3Data' & block4Data & block5Data & block6Data
		completeReportPageEmbed = completeReportPage  'block1DataEmbed & block2Data & block3DataEmbed' & block4Data & block5Data & block6Data
		completeReportPage = replace(completeReportPage,"<!--emr","")  'block1DataEmbed & block2Data & block3DataEmbed' & block4Data & block5Data & block6Data
		completeReportPage = replace(completeReportPage,"emr-->","")  'block1DataEmbed & block2Data & block3DataEmbed' & block4Data & block5Data & block6Data
		
		if emailReport then ' email report to a single email address
			if not isNull(parseEmail(singleEmail)) then	' valid email address ' ssi/functions_formatting		
				if isNull(singleEmailSubject) then singleEmailSubject = defaultSingleEmailSubject

				singleEmailBodyHtml =						"<tr>" & chr(10)
			'	singleEmailBodyHtml = singleEmailBodyHtml & "  <td colspan='" & emailColSpan & "'>&nbsp;<br>" & parseCR(singleEmailBody) & "<br>&nbsp;</td>" & chr(10)
				singleEmailBodyHtml = singleEmailBodyHtml & "  <td colspan='" & emailColSpan & "'>" & parseCR(singleEmailBody) & "</td>" & chr(10)
				singleEmailBodyHtml = singleEmailBodyHtml & "</tr>" & chr(10)
				if isNull(singleEmailBody) then singleEmailBodyHtml = ""

	'			+++++	Assemble page to email
				htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & singleEmailBodyHtml & getBlockHtmlCloseTable() & completeReportPage & getBlockHtmlFooter()
				htmlEmailMessageEmbed = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & singleEmailBodyHtml & getBlockHtmlCloseTable() & completeReportPageEmbed & getBlockHtmlFooter()

	'			Response.Write ( htmlEmailMessage )

	'			+++++	Email report to single email address
				if sendEmailImage(imageArray,singleEmail, Application("mainEmail"),singleEmailSubject,htmlEmailMessageEmbed,0) then msgCode = 2 ' report emailed ' ssi/functions_formatting
	'			+++++	Email copy of report to the site admin
	'			if sendEmailImage(imageArray,application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessageEmbed,0) and msgCode <> 2 then msgCode = 3 ' ssi/functions_formatting
	'			call sendEmailImage(imageArray,application("mainEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessageEmbed,0) ' ssi/functions_formatting

				else
					msgCode = 1 ' not valid email address
			end if
		end if

	'	+++++	Prepare status messages
		select case msgCode
			case "1"
				msgText = "Please enter a valid email address to send this graph to.<br>&nbsp;"
			case "2"
				msgText = "The graph has been emailed to " & singleEmail & " <font color='#009900'>successfully</font>.<br>&nbsp;"
			case "3"
				msgText = "The graph has been emailed to " & application("adminEmail") & " <font color='#009900'>successfully</font>.<br>&nbsp;"
			case else
				msgText = ""
		end select

	'	+++++	Display message text if needed
		if msgText <> "" then
			Response.Write("</td></tr>")
			call displayMsg(msgText) ' functions_extras
			Response.Write("<tr><td colspan='" & colspan & "' align='center'>" & chr(10))
		end if
		
		set rsDB = Nothing
		
		if autoCreate then ' do automated task 
	'		+++++	Assemble page to email
			autoEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & completeReportPageEmbed & getBlockHtmlFooter()
	'		Response.Write ( autoEmailMessage )

	'		+++++	Email copy of report to the site admin
	'		call sendEmail(application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
	'		call sendEmail(application("mainEmail"), makeValidEmail(singleEmail),singleEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting

			if task = "current" then ' leader requested single email
	'			+++++	Email report to single email address
				msgCode = 1
				if not isNull(parseEmail(leaderEmail)) then
					if sendEmail(leaderEmail, Application("mainEmail"),singleEmailSubject,autoEmailMessage,0) then msgCode = 2 ' report emailed ' ssi/functions_formatting
		
	'				call sendEmail(application("adminEmail"), leaderEmail,autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
					if msgCode = 2 then Response.Redirect("group_menu.asp?msgCode=1")
				end if
			end if
			
			Response.Write("Group " & groupCode & " graph created") ' scheduled task run response message

			else ' display page in browser with extra report options 
				Response.Write(reportPageTitle & completeReportPage & getBlockCrLfHtml(colspan))
				
				if Request.QueryString("type") <> "print" then ' show options

	'				Display 'View narrative text results' links
					'if lblVersion <> "13EG" and lblVersion <> "13EM" and lblVersion <> "13EF" then Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & "<tr><td><a href='../instruments/results.asp" & printLinkUrl & "' class='linkMed'><img src='../images/system/icon_print.gif' width='18' height='18' border='0'>&nbsp;Click here to view the graph and narrative text results for this record</a><br>&nbsp;</td></tr>" ) '& getBlockHtmlCloseTable()
					
	'				Display Asset Comparison Options

					if right(ID,1) = "A" then ' list comparison options
						'response.write "<table border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>" & chr(10)
						response.write "	<tr class='heading1'>" & chr(10)
						response.write "		<td class='tableStyle2aDiv' colspan='" & colspan & "'><br>&nbsp;ASSET Comparison Options:</td>" & chr(10)
						response.write "	</tr>" & chr(10)
						response.write "	<tr>" & chr(10)
						response.write "		<td colspan='" & colspan & "' align='left'>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='asset_comparison.asp?ID=" & ID & "&compGroupCode=0" & "' class='linkMed'>Create a new ASSET comparison</a></td>" & chr(10)
						response.write "	</tr>" & chr(10)

				'		++++++++  check to see if this asset has existing comparisons
						if session("adminAccess") then
							Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object
							nID = ID
							if right(nID,2)="TA" then nID=left(nID,(len(nID)-2))
							if right(nID,2)="PA" then nID=left(nID,(len(nID)-2))
							if right(nID,1)="A" then nID=left(nID,(len(nID)-1))
							if isNumeric(nID) and nID <> "" then
								SQL = "SELECT compLblVer, compGroupCode FROM log.assetInfo WHERE compAssetID = " & nID
								rsDB.Open SQL,logConn,0,1
							
								while not rsDB.EOF ' record found
									compGroupCode = rsDB("compGroupCode")
					'				compDemandCount = rsDB("compDemandCount")
									compLblVer = rsDB("compLblVer")
									Response.Write("<tr><td colspan='" & colspan & "'>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & frameName & "_comparison.asp?ID=" & ID & "&compGroupCode=" & compGroupCode & "' class='linkMed'>View ASSET ID# " & ID & " and group " & compGroupCode & " " & getLblText(compLblVer) & "</a></td></tr>" & chr(10))
									rsDB.MoveNext
								wend
								rsDB.Close
								set rsDB = Nothing
							end if
						end if
						Response.Write "	<tr><td colspan='" & colspan & "'>&nbsp;<br>&nbsp;<br></td></tr>" & chr(10)
						response.write "</td></tr></tbody></table>"
					end if ' ID <> 0

	'				Display 'email page' links and info
					Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())

	'				Display 'printer friendly' link		
					'Response.Write("<div align='center'><a href='" & frameName & ".asp?type=print&lbl=" & lblVersion & "&ID=" & ID & "&ng=" & newGroupCode & "' target=_blank><img src='../images/system/icon_printer_friendly.png' border='0'></a></div>" & chr(10))

				end if	
		end if
	end if

	if personalPrivacy then
%>
	<br><p><b>Participant requested privacy</b></p>
<%
	end if
%>
	</td>
  </tr>	
</table>
</center></div>
<script language="JavaScript">
<!--
	var form = document.reportForm;
	
	function changeGraphColor (obj) {
		form.cpGraphColor.value = obj.value;
		form.cpColorChange.value = '1';
		form.submit();
	} //changeGraphColor

	document.getElementById('graphColor').value="<%=cpGraphColor%>";
//-->
</script>

<!--#include virtual='/ssi/footer_admin.asp'-->

    <!-- Email This Page Modal -->
<div class="modal fade" id="myModal" tabindex="-1" role="dialog" aria-labelledby="myModalLabel">
  <div class="modal-dialog" role="document">
    <div class="modal-content">
      <div class="modal-header">
        <button type="button" class="close" data-dismiss="modal" aria-label="Close"><span aria-hidden="true">&times;</span></button>
        <h4 class="modal-title" id="myModalLabel">Email This Polar Graph</h4>
        <p class="small">This polar graph will be sent to the email(s) specified below..</p>
      </div>
      <div class="modal-body">

            <form class="form-horizontal" data-toggle="validator" id="myForm" role="form">
			<%
			dim line1, showLine1
			line1 = True
			For i = 1 To maxEmails
			
            if line1 = True then
				showLine1 = " in "
				else
					showLine1 = ""
			end if
			%>
            
            
              <div class=" form-group has-feedback collapse <%=showLine1%> allLines " id="rowNum<%=i%>" style="margin-bottom:2px;">
                <label for="emailTo<%=i%>" class="col-sm-3 control-label">Send To</label>
                <div class="col-sm-9">
                  <input type="email" class="form-control" id="emailTo<%=i%>" name="emailTo<%=i%>" placeholder="Email Address" >
	              <span class="glyphicon  form-control-feedback" aria-hidden="true" id="glyphEmailTo<%=i%>"></span>
                </div>
              </div>
              
			<%
			line1 = False
			Next
			%>
            <div class="row" style="padding-bottom:5px;">
                <div class="col-sm-offset-3 col-sm-6">
                    <button type="button" class="btn btn-sm btn-default collapse in text-left" id="addAnotherBtn">
                        <span class="glyphicon glyphicon-plus" aria-hidden="true"></span> Add Another Email</button>
                    <input type="hidden" name="rowCounter" id="rowCounter" value="1">            
                </div>		              
            </div>
              <div class="form-group">
                <label for="emailBody" class="col-sm-3 control-label">Extra text for the body of the email</label>
                <div class="col-sm-9">
                  <textarea class="form-control" rows="5" id="emailBody" name="emailBody" maxlength="500" placeholder="Max characters: 500"></textarea>
                </div>
              </div>
              <div class="form-group">
                <div class="col-sm-offset-3 col-sm-9">
                  <button type="button" class="btn btn-primary" id="submitBtn" onClick="validate();">Send</button>
                </div>
              </div>
            </form>

        
      </div>
      <div class="modal-footer">
        <button type="button" class="btn btn-default" data-dismiss="modal">Close</button>
      </div>
    </div>
  </div>
</div>


<%
printFriendlyLink =  frameName & ".asp?type=print&lbl=" & lblVersion & "&ID=" & ID & "&ng=" & newGroupCode
%>
<script type="text/javascript">
	$( "#btnPrintPolar" ).click(function() {
	$('.btn').blur();
	window.open('<%=printFriendlyLink%>', '_blank');
});

function emailToPDF(validEmailArr){
	var emailFlag = "1";
	
	numEmails = validEmailArr.length; //get number of emails
	
	var emailSubject = "<%=pageTitle%>";
	var emailSubject = encodeURIComponent(emailSubject);
	var emailBody = $( "#emailBody" ).val();
	var emailBody = encodeURIComponent(emailBody);
	var attachment = '<%=lastNameSan%>_<%=ID%>_<%=uniqueKey%>_assessmentResults.pdf';
	
	for (i = 0; i < numEmails ; i++) {
		var emailTo = ( validEmailArr[i] );
		createPdfOutput(emailFlag,'<%=lastNameSan%>','<%=ID%>','1',emailTo,emailSubject,emailBody,attachment,'<%=uniqueKey%>');
	}
}

function validateEmail(email) {
    var re = /^(([^<>()\[\]\\.,;:\s@"]+(\.[^<>()\[\]\\.,;:\s@"]+)*)|(".+"))@((\[[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}])|(([a-zA-Z\-0-9]+\.)+[a-zA-Z]{2,}))$/;
    return re.test(email);
}

function checkAllEmpty(){
//	alert("validate");
	var maxEmails = <%=maxEmails%>;
	var validate = 0;
	for (count = 1; count <= maxEmails ; count++) {
		var email = $("#emailTo" +count).val();
		if (email) {
			validate = validate + 1;
		}
	}
	return validate;
}

function validate() {
	var maxEmails = <%=maxEmails%>;
	var checkEmpty = checkAllEmpty();
	if (checkEmpty > 0) {
		var validateOK = 1;
		var validEmailArr = [];
		for (i = 1; i <= maxEmails ; i++) {
			var email = $("#emailTo" +i).val();
			if (email) {
				if (validateEmail(email)) {
					$("#rowNum" +i).removeClass("has-error");
					$("#rowNum" +i).addClass("has-success");
					$("#glyphEmailTo" +i).removeClass("glyphicon-remove");
					$("#glyphEmailTo" +i).addClass("glyphicon-ok");
					validEmailArr.push(email); //email is valid, add to array
					} else {
					$("#rowNum" +i).addClass("has-error");
					$("#glyphEmailTo" +i).addClass("glyphicon-remove");
					validateOK = 0;
				}
					//	  return false;
			}
		}
	}else{
		validateOK = 0;
		alert("Please fill in at least one email address before you submit the form.");
	}
	
	if 	(validateOK != 0) {
		emailToPDF(validEmailArr);
	}
}

</script>
</body>
</html>
