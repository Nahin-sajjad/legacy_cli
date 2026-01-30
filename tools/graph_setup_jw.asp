<%
'	Ver 3.2 2/20/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true

'	This page is created as an ASP variable which allows these functions:
'	1)	Page create through the autoCreate server scheduled task:
'		(page data assembled and emailed automatically)
'	2)	Page viewed by administrator:
'		(page data assembled and displayed with search and email options)
'	3)	Page emailed by administrator:
'		(page data assembled, extra text added, emailed and then display page with status message and search and email options)

	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")
	
	imageUrl = "../" ' local web
	if session("onWeb") then imageUrl = "http://www." & application("domainName") & "/"
	
	ID = Request.QueryString("ID") ' request for a single record 13R,13O,13A, or 13C
'	if ID = "" or not isNumeric(ID) then Response.Redirect("../admin/inventory.asp?msgCode=1&search=hold")
	
%>
	<!--#include virtual='/ssi/dbconn.asp'-->
<%

	if not(session("adminAccess")) then
		if ID="" or not isNumeric(ID) then 'jw
			personalPrivacy = true 'jw
		else 'jw
			set rsDB = Server.CreateObject("ADODB.Recordset")
			SQL = "select personalPrivacy from contact where id=" & ID
			rsDB.Open SQL, instConn, 0,1
			if not rsDB.EOF and not rsDB.BOF then
				personalPrivacy = rsDB("personalPrivacy")
			else
				personalPrivacy = false
			end if
			set rsDB = Nothing
		end if 'jw
		'setup correctly for group evaluator composite from CP
		if personalPrivacy = true then
			if Request.QueryString("ng") <> "" and isNumeric(Request.QueryString("ng")) then
				personalPrivacy = false 'ok to output composite
			end if
		end if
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
		tableWidth = 620
		colspan = 2
		
		emailTableWidth = tableWidth
		emailColSpan = colSpan
		
		pageTitle = "Graph"

		set rsDB = Server.CreateObject("ADODB.Recordset")	
		
		sub noRecords(idNum) ' error, redirect
			set rsDB = nothing
			if session("passAccess") then Response.Redirect("../kb/menu_inventory.asp?msgCode=1&search=hold")
			Response.Redirect("../" & application("cartFolder") & "/account.asp?msgCode=10&eCode=" & idNum)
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
			if parseLblVersion <> "C" and parseLblVersion <> "A" then Response.redirect("../" & application("graphFolder") & "/graph_setup.asp?lbl=13" & parseLblVersion & "&ng=" & parseGroupCode ) ' create an overlay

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
					assetID = left(ID,(len(ID)-1))
					if not isNumeric(assetID) then call noRecords(4)
					
					SQL = "SELECT contact.*, style1, style2, style3, style4, style5, style6, style7, style8, style9, cMean, zip, city, state FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID WHERE (contact.ID = " & assetID & ")"
					if not session("passAccess") then SQL = SQL & " AND groupCode=" & session("memberGroupCode")
	'				Response.Write("<br>SQL=" & SQL )
					rsDB.Open SQL, assetConn, 0,1
					if rsDB.BOF and rsDB.EOF then ' no record found
						rsDB.Close
						call noRecords(5)
					end if

					lblVersion = "13A"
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
						
					SQL = "SELECT contact.*, style1, style2, style3, style4, style5, style6, style7, style8, style9, cMean, zip, city, state, demog.sex, demog.age, demog.completed_education FROM (contact INNER JOIN userInfo ON contact.ID = userInfo.ID) INNER JOIN demog ON contact.ID=demog.ID WHERE (contact.ID = " & ID & ")"
					if not session("passAccess") then SQL = SQL & " AND groupCode=" & session("memberGroupCode")
			'		if not session("adminAccess") then SQL = SQL & " AND groupCode=" & session("groupCode")
	'				Response.Write("<br>SQL=" & SQL )
					rsDB.Open SQL, instConn, 0,1
					if rsDB.BOF and rsDB.EOF then ' no record found
						rsDB.Close
						call noRecords(7)
					end if
			
					lblVersion = rsDB("lblVersion")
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
						groupCode = session("memberGroupCode")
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
		SQL = "SELECT settings.graphColor, settings.graphOverlayColor, settings.showName FROM settings WHERE ID = " & subAdminID
		rsDB.Open SQL, adminConn,0,1
		if not rsDB.BOF and not rsDB.EOF then ' record found
	'		if not isNull(rsDB("graphColor")) then graphColor = rsDB("graphColor")
	'		if not isNull(rsDB("graphOverlayColor")) then graphOverlayColor = rsDB("graphOverlayColor")
			showName = rsDB("showName")
		end if
		rsDB.Close

		select case lblVersion
			case "13R"
				graphVersion = "Individual Inventory (ASI)"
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
				
			case "13EG"
				graphVersion = "Evaluation Group Composite graph (360&deg; ASI)"
				if ID = "" then extraWhereSql = " AND (lblVersion='13EM' OR lblVersion='13EF')" ' calculate composite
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
				
			case "13EF"
				graphVersion = "Female Evaluation Composite graph (360&deg; ASI)"
				if ID = "" then
					extraWhereSql = " AND ((lblVersion='13EM' OR lblVersion='13EF') AND sex=2)" ' calculate composite
					else ' ID SET
						graphVersion = "Female Evaluation Inventory (360&deg; ASI)"
						if showName then graphVersion = full_name & "<br>" & graphVersion				
				end if
				graphColor = application("graphColor360F")
			
			case "13EMF" ' special case
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13EM&comlbl=13EF") ' create an overlay

			case "13G"
				graphVersion = "Group Composite graph (ASI)"
				extraWhereSql = " AND lblVersion='13R'" ' calculate composite
				graphColor = application("graphColorAsiComp") ' graphColor = "cccccc"
			
			case "13M"
				graphVersion = "Male Composite graph (ASI)"
				extraWhereSql = " AND lblVersion='13R' AND sex=1" ' calculate composite
				graphColor = application("graphColorAsiComp")
				graphColor2 = application("graphColorAsiM")
				brushStyle = 4
			
			case "13F"
				graphVersion = "Female Composite graph (ASI)"
				extraWhereSql = " AND lblVersion='13R' AND sex=2" ' calculate composite
				graphColor = application("graphColorAsiComp")
				graphColor2 = application("graphColorAsiF")
				brushStyle = 4
			
			case "13MF" ' special case
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13M&comlbl=13F") ' create an overlay
				
			case "13GO"
				graphVersion = "Group Composite graph (OASI)"
				extraWhereSql = " AND lblVersion='13O'" ' calculate composite
				graphColor = application("graphColorOasiComp")
			
			case "13MO"
				graphVersion = "Male Composite graph (OASI)"
				extraWhereSql = " AND lblVersion='13O' AND sex=1" ' calculate composite
				graphColor = application("graphColorOasiComp")
				graphColor2 = application("graphColorAsiM")
				brushStyle = 4
		
			case "13FO"
				graphVersion = "Female Composite graph (OASI)"
				extraWhereSql = " AND lblVersion='13O' AND sex=2" ' calculate composite
				graphColor = application("graphColorOasiComp")
				graphColor2 = application("graphColorAsiF")
				brushStyle = 4
			
			case "13MFO" ' special case
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13MO&comlbl=13FO") ' create an overlay
				
			case "13C"
				graphVersion = "Database Composite"
				if showName then graphVersion = "Database Composite ID# " & ID & "<br>" & title
				graphColor = application("graphColorComposite")
			
			case "13CM" ' special case DB Composite / males overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13M&comID=" & Request.QueryString("subID")) ' create an overlay
				
			case "13CM" ' special case DB Composite / females overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13F&comID=" & Request.QueryString("subID")) ' create an overlay
			
			case "13A"
				graphVersion = "Situational Inventory (ASSET)"
				if showName then graphVersion = full_name & "<br>" & graphVersion
				graphColor = application("graphColorAsset")
			
			case "13AM" ' special case ASSET / males overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13M&comID=" & Request.QueryString("subID")) ' create an overlay
				
			case "13AF" ' special case ASSET / females overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13F&comID=" & Request.QueryString("subID")) ' create an overlay	
				
			case "13ROO" ' special case ASI / OASI overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13G&comlbl=13GO") ' create an overlay
			
			case "13MOO" ' special case OASI / males overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13M&comlbl=13GO") ' create an overlay
			
			case "13FOO" ' special case OASI / females overlay
				Response.redirect("../" & application("graphFolder") & "/graph_setup_overlay.asp?lbl=13F&comlbl=13GO") ' create an overlay
				
			case else
				 call noRecords(11) ' invalid lblVersion
				 
		end select
		
	'	+++++	Calculate group composite and populate scores(,) array
		if ID = "" then ' 13EG,13EM,13EF,13G,13M,13F,13GO,13MO,13FO (special case 13MF & 13MFO)
			select case lblVersion
				case "13EG","13EM","13EF","13G","13M","13F","13GO","13MO","13FO"
				
					subSql = getCompositeSql(extraWhereSql,groupCode) ' display_style_scores
							
					rCount = 0
					rsDB.Open subSql,instConn,1,1
					if rsDB.BOF and rsDB.EOF then ' no record found
						rsDB.Close
						call noRecords(12)
					end if
			
					rCount = rsDB("rCount") ' count(demog.ID) AS rCount
									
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
			case "13R","13O","13A"
				graphTitle = graphVersion & " : Group " & groupCode & " : ID# " & ID
			
			case "13EG","13EM","13EF","13G","13M","13F","13GO","13MO","13FO"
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

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoadMenu%>" background="../images/background.gif" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->

<%
	if not personalPrivacy then
			if Request.QueryString("type") <> "print" then ' show options

'				Display 'printer friendly' link		
				Response.Write("<div align='center'><a href='" & frameName & ".asp?type=print&lbl=" & lblVersion & "&ID=" & ID & "&ng=" & newGroupCode & "' target=_blank><img src='../images/system/icon_printer_friendly.png' border='0'></a></div>" & chr(10))

			end if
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
		set Image = Server.CreateObject("AspImage.Image") ' Set Image here, not in function because the AspImage object can only be created once
		graphName = createGraph(graphColor,graphColor2,brushStyle,"large") ' ssi/graph.asp, draws and saves graph then returns the graph name
		set Image = nothing
	'	graphName used by sendEmailImage() also

	'	Add graph to html or embed for email
		newGraphUrl = imageUrl & "results/graphs/" & graphName
		imagePath = server.MapPath("/results/graphs") & "\" & graphName ' used in sendEmailImage
	'	Response.Write ("<br>imagePath=" & imagePath)
		
		dim imageArray(1,1) ' image + 1 legend images
		imageArray(0,0) = imagePath
		imageArray(0,1) = graphName
		
		block1Data = "<tr><td align='center'><img src='<!--replaceUrl-->' border='0'></td></tr>"
		block1Data = getBlockHtmlOpenTable(emailTableWidth,"") & block1Data & getBlockHtmlCloseTable()' & "&nbsp;"

		block1DataEmbed = replace(block1Data,"<!--replaceUrl-->",graphName) ' Prepare graph to be embedded in an email
		block1Data = replace(block1Data,"<!--replaceUrl-->",newGraphUrl) ' prepare graph for html
		
	'	+++++	Create block2Data, scores info
		call sortScores() '../ssi/display_style_scores.asp
	'	Adjust text for light grey done in ssi/graph.asp
		block2Data = displayScores(570) '../ssi/display_style_scores.asp
	'	Response.Write(block2Data)
		
		function recordInfo(lblVersion)
			select case lblVersion
				
				case "13R", "13O"
					recordInfo = graphVersion
					recordInfo = recordInfo & ": " & sexHtml & age & ": Edu:" & edu
					if showName then recordInfo = recordInfo & ":&nbsp;<a href='../admin/inventory_display.asp?ID=" & ID & "' class='linkMed'>ID# " & ID & "</a> :&nbsp;<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>Group " & groupCode & "</a>"
					
				case "13EG", "13EM", "13EF"
					recordInfo = graphVersion
					if showName then recordInfo = recordInfo & ":&nbsp;<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>Group " & groupCode & "</a>"
					recordInfo = recordInfo & "<br>" & rCount & " records are in this evaluation composite."
					recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "&nbsp;<font color='#996600'>(" & sdAge & ")</font><br>Average Education:&nbsp;" & avgEdu & "&nbsp;<font color='#996600'>(" & sdEdu & ")</font>"
			'		recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "<br>Average Education:&nbsp;" & avgEdu
					if ID <> "" then ' ID set
						recordInfo = graphVersion
						recordInfo = recordInfo & ": " & sexHtml & age & ": Edu:" & edu
						if showName then recordInfo = recordInfo & ":&nbsp;<a href='../admin/inventory_display.asp?ID=" & ID & "' class='linkMed'>ID# " & ID & "</a> :&nbsp;<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>Group " & groupCode & "</a>"
					end if
					
				case "13A"
					recordInfo = graphVersion
					if showName then recordInfo = recordInfo & ":&nbsp;<a href='../admin/asset_edit.asp?ID=" & ID & "' class='linkMed'>ID# " & ID & "</a>&nbsp;:&nbsp;<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>Group " & groupCode & "</a>"
					
				case "13C" ' database composite
					recordInfo = "Database Composite"
					if showName then recordInfo = recordInfo & " <a href='../admin/composites_db_edit.asp?compositeID=" & ID & "' class='linkMed'>ID# " & ID & "</a>"
					recordInfo = recordInfo & "<br>" & rCount & " records are in this composite."
					recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "&nbsp;<font color='#996600'>(" & sdAge & ")</font><br>Average Education:&nbsp;" & avgEdu & "&nbsp;<font color='#996600'>(" & sdEdu & ")</font>"
					recordInfo = recordInfo & "<br>" & buildText
				
				case else ' 13G, 13GO, 13F, 13FO, 13M, 13MO
					recordInfo = graphVersion
					if showName then recordInfo = recordInfo & ": <a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>Group " & groupCode & "</a>"
					recordInfo = recordInfo & "<br>" & rCount & " records are in this group composite."
					recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "&nbsp;<font color='#996600'>(" & sdAge & ")</font><br>Average Education:&nbsp;" & avgEdu & "&nbsp;<font color='#996600'>(" & sdEdu & ")</font>"
			
			end select
		end function

	'	+++++	Create block3Data, graph legend and info
		legendUrl = imageUrl & "results/graphs/legend_" & graphName
		legendPath = server.MapPath("/results/graphs") & "\legend_" & graphName
		
	'	Prepare images to embed in email
		imageArray(1,0) = legendPath
		imageArray(1,1) = "legend_" & graphName
		
		block3Data = "<tr><td colspan='2'>&nbsp;<br><b>Legend:</b><br><img src='" & getServerImageUrl() & "images/spacer_h1.gif' width='" & emailTableWidth & "' height='2'></td></tr>" & chr(10)
		block3Data = block3Data & "<tr>"
		block3Data = block3Data & "  <td width='70'><img src='<!--replaceUrl-->' border='0' class='imageStyle1'>&nbsp;</td>"
		block3Data = block3Data & "  <td valign='top'>" & recordInfo(lblVersion) & "</td></tr>"
	'	block3Data = block3Data & "<font color='#" & graphColor & "'>" & recordInfo(lblVersion) & "</font></td></tr>"
		if showSD then block3Data = block3Data & "<tr><td></td><td><small><font color='#996600'>* Numbers in parenthesis are the Standard Deviation</font></small></td></tr>"
		block3Data = getBlockHtmlOpenTable(emailTableWidth,"") & block3Data & getBlockHtmlCloseTable()' & "&nbsp;"

		block3DataEmbed = replace(block3Data,"<!--replaceUrl-->","legend_" & graphName) ' Prepare graph to be embedded in an email
		block3Data = replace(block3Data,"<!--replaceUrl-->",legendUrl) ' prepare graph for html
		
	'	+++++++++++++++++++++++++++++++++++++++
	'	+++++	Create report options form html for admin page
		reportFormOpenHtml =					  "<form method='post' action='" & frameName & ".asp?ID=" & ID & "&ng=" & newGroupCode & "&lbl=" & lblVersion & "' name='reportForm' id='reportForm'>" & chr(10)
		reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='formSubmitted' value='true'>" & chr(10)
		reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='emailReport' value='false'>" & chr(10)
			
		reportFormCloseHtml = "</form>" & chr(10)

	'	+++++	Create email report to an address form html for admin page
		emailFormHtml = makeEmailFormHtml(ID,frameName,emailColSpan,singleEmail,singleEmailSubject,singleEmailBody) ' functions_formatting

	'	+++++++++++++++++++++++++++++
	'	+++++	Create html for all pages
		completeReportPage = block1Data & block2Data & block3Data' & block4Data & block5Data & block6Data
		completeReportPageEmbed = block1DataEmbed & block2Data & block3DataEmbed' & block4Data & block5Data & block6Data
		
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
			Response.Write("<tr><td colspan='" & colSpan & "' align='center'>" & chr(10))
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
				Response.Write(reportPageTitle & completeReportPage & getBlockCrLfHtml(colSpan))
				
				if Request.QueryString("type") <> "print" then ' show options

	'				Display 'View narrative text results' links
					if lblVersion <> "13EG" and lblVersion <> "13EM" and lblVersion <> "13EF" then Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & "<tr><td><a href='../instruments/results.asp" & printLinkUrl & "' class='linkMed'><img src='../images/system/icon_print.gif' width='18' height='18' border='0'>&nbsp;Click here to view the graph and narrative text results for this record</a><br>&nbsp;</td></tr>" & getBlockHtmlCloseTable())

	'				Display 'email page' links and info
					Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())

	'				Display 'printer friendly' link		
					Response.Write("<div align='center'><a href='" & frameName & ".asp?type=print&lbl=" & lblVersion & "&ID=" & ID & "&ng=" & newGroupCode & "' target=_blank><img src='../images/system/icon_printer_friendly.png' border='0'></a></div>" & chr(10))

				end if	
		end if
	end if
%>
<%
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

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
