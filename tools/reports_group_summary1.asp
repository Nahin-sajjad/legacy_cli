<%	
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com
'	Component ver 1.1 5/4/2006

	Response.Buffer = true

'	This page is created as an ASP variable which allows these functions:
'	1)	Page create through the autoCreate server scheduled task:
'		(page data assembled and emailed automatically)
'	2)	Page viewed by administrator:
'		(page data assembled and displayed with search and email options)
'	3)	Page emailed by administrator:
'		(page data assembled, extra text added, emailed and then display page with status message and search and email options)

'	Set this page as a scheduled task to run sunday mornings at 1:00 am

	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")
	
	autoCreate = false ' use true for testing
	select case task
		case "auto"
			autoCreate = true
			
		case "closeGroup" ' current report requested
			autoCreate = true
			
		case "current" ' current report requested
			autoCreate = true
		'	check for email address
			
		case else ' verify admin logged in
			if not session("passAccess") then
				if not session("memberAccess") and not session("passAccess") then response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
				if session("memberAccess") and session("accountType") <> 2 then response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
			end if
	end select

'	function in this page:
'	showOnePlace()
'	createBlock()

	groupCode = Request.QueryString("gc")
	if groupCode = "" or not isNumeric(groupCode) then Response.Redirect("../" & application("cartFolder") & "/account.asp?msgCode=6&searchText=" & groupCode)
	
	session("menuGroupCode") = groupCode ' for admin nav menu
	if not autoCreate and session("passAccess") then onLoadMenu = "parent.nav.document.menuGroupCode.searchText.value='" & groupCode & "';"

'	if not session("passAccess") and not session("memberAccess")then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
'	if not session("passAccess") and (not session("memberAccess") or session("accountType") <> 2 )then Response.Redirect("account_login.asp?task=logout")

%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/functions_formatting1.asp'-->

	<!--#include virtual='/ssi/functions_record_display.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->
	
<%
'	+++++	Define page vars
	frameName = "reports_group_summary"
	tableWidth = 544
	colSpan = 7
	subTableWidth = 600
	
	emailTableWidth = tableWidth
	emailColSpan = colSpan
	
	pageSingle = "group"
	pageMultiple = "groups"
	
'	personalPrivacyColor = "#666633"
	
	pageTitle = "Group " & groupCode & " Summary"
	basePageTitle = "<a href='../admin/reports.asp' class='linkHeading'>Reports:</a>&nbsp;"
	if not session("passAccess") then basePageTitle = ""
	
'	Test for group leader access permission
'	if not session("adminAccess") and cStr(groupCode) <> cStr(session("groupCode")) then Response.Redirect("menu_group_leader.asp?msgCode=1")

'	+++++	Common html blocks
	iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
	iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
'	+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	Get group log info : groupCode variable is always set
'	+++++	Same code on reports_group_summary.asp and groups_display.asp
	ID = 0 ' account.ID
	SQL = "SELECT info.*, infoInfo.*, assetInfo.* FROM (info INNER JOIN infoInfo ON info.logID = infoInfo.logID) LEFT JOIN assetInfo ON info.logID=assetInfo.logID WHERE groupCode=" & groupCode
	rsDB.Open SQL,logConn,0,1
	if not rsDB.BOF and not rsDB.EOF then
		logID = rsDB("ID")
		groupName = rsDB("groupName")
			
		activeRecord = rsDB("activeRecord") ' This record will be used by all admin area features

		dateCollected = rsDB("dateCollected")
		if not isDate(dateCollected) then dateCollected = "N/A"
		if isNull(dateCollected) then dateCollected = "N/A"
			
		dateClosed = rsDB("dateClosed") ' 6/8/7
		dateClosedText = dateClosed
		if not isDate(dateClosed) then dateClosedText = "N/A"
		if isNull(dateClosed) then dateClosedText = "N/A"
		if dateClosedText = "N/A" and activeRecord then dateClosedText = "<font color='#009900'>Group open</font>, closing:" & rsDB("dateEnd")
			
'		dateAdded = rsDB("dateAdded")
'		if not isDate(dateAdded) then dateAdded = "N/A"
'		if isNull(dateAdded) then dateAdded = "N/A"
		
		userName = rsDB("userName")
		if isNull(userName) or userName = "" then userName = "N/A"
		password = rsDB("password")
		if isNull(password) or password = "" then password = "N/A"
		
		leaderName = getGroupLeaderName("",rsDB("ID")) ' functions_record_display
		if isNull(leaderName) or leaderName = "" then leaderName = "No leader name on file"
		leaderEmail = getGroupLeaderEmail(rsDB("ID")) ' functions_record_display
		leaderPhone = getGroupLeaderPhone(rsDB("ID")) ' functions_record_display
		
		notes = rsDB("notes")
		if isNull(notes) or notes = "" then notes = "N/A"
			
		activeAsiHtml = ""
		activeAsi = rsDB("asiAllowed")
		if activeAsi then activeAsiHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the ASI Inventory online"
		
		activeOasiHtml = ""
		activeOasi = rsDB("oasiAllowed")
		if activeOasi then activeOasiHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the OASI Inventory online"
		
		activeAssetHtml = ""
		activeAsset = rsDB("assetAllowed")
		if activeAsset then activeAssetHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the ASSET Inventory online"
			
		resultsAccessHtml = ""
		resultsAccess = rsDB("resultsAccess")
		if resultsAccess then resultsAccessHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> view their Inventory results online"
		
'		userPrivacy = rsDB("userPrivacy") ' Participant personal data kept private from Certified Practitioners
		groupTypeID = rsDB("groupTypeID")
		if groupTypeID <> 2 then
			if get360Count1(groupCode, 0) > 0 then groupTypeID = 2 'activeRecord false or true
		end if
		
		asiCount = rsDB("asiCount")
		asiCountM = rsDB("asiCountM")
		asiCountF = rsDB("asiCountF")
		asiCountU = rsDB("asiCountU")
		oasiCount = rsDB("oasiCount")
		assetCount = rsDB("assetCount")
		
'		+++++	Get 360 focal group record count info
		evaluatorCount = getEvaluatorCount(groupCode,0) ' functions_extras
'		-1 = not a 360 group, 0 = valid 360 feedback group; no
	
		asiUsers = rsDB("asiUsers")
		oasiUsers = rsDB("oasiUsers")
		assetUsers = rsDB("assetUsers")

	'	formUsed = rsDB("formUsed")
	'	coverSheet = rsDB("coverSheet")
		extraDemog = rsDB("extraDemog")
	'	codeSheet = rsDB("codeSheet")
	'	printoutFile = rsDB("printoutFile")
		
		extraLogInfo = ""
	'	if not isNull(formUsed) then extraLogInfo = extraLogInfo & "Form used: " & formUsed & ", "
	'	if coverSheet then extraLogInfo = extraLogInfo & "Cover Sheet on file, "
		if extraDemog then extraLogInfo = extraLogInfo & "Extra demographics on file, "
	'	if codeSheet then extraLogInfo = extraLogInfo & "Code Sheet on file, "
	'	if printoutFile then extraLogInfo = extraLogInfo & "Print out on file"
		if right(extraLogInfo,2) = ", " then extraLogInfo = left(extraLogInfo,len(extraLogInfo)-2)
		
'		get any asset comparison info from the log
		prevCompLblVer = rsDB("compLblVer")
		prevCompGroupCode = rsDB("compGroupCode")
		prevCompAssetID = rsDB("compAssetID")
		prevDemandCount = rsDB("compDemandCount")
	end if
	rsDB.Close
	
'	+++++	Assemble group log info html
	groupInfo = "<tr><td colspan='" & colSpan & "'>" & chr(10)
	if groupTypeID = 2 then groupInfo = groupInfo & "<font color='#" & application("graphColor360") & "'><b>Group " & groupCode & " is a 360&deg; feedback group</font></b><br>&nbsp;<br>"
	groupInfo = groupInfo & "<b>Group Name:</b> " & groupName
	groupInfo = groupInfo & "<br><b>Group Leader:</b> " & leaderName
	if leaderEmail <> "" then groupInfo = groupInfo & ", " & leaderEmail
	if leaderPhone <> "" then groupInfo = groupInfo & ", " & leaderPhone
	if asiUsers > 0 or oasiUsers > 0 or assetUsers > 0 then		
		groupInfo = groupInfo & "<br>&nbsp;<br><b>Expected participants:</b> " & formatS(asiUsers,"ASI","ASI's")
		groupInfo = groupInfo & ", " & formatS(oasiUsers,"OASI","OASI's")
		groupInfo = groupInfo & ", " & formatS(assetUsers,"ASSET","ASSET's")
		groupInfo = groupInfo & ", Total: " & formatS(asiUsers+oasiUsers+assetUsers,"Inventory","Inventories")
	end if
	groupInfo = groupInfo & "<br><b>Actual participants:</b> " & formatS(asiCount,"ASI","ASI's") & " (" & asiCountM & "M|" & asiCountF & "F|" & asiCountU & "U)"
	groupInfo = groupInfo & ", " & formatS(oasiCount,"OASI","OASI's")
	groupInfo = groupInfo & ", " & formatS(assetCount,"ASSET","ASSET's")
	if evaluatorCount > -1 then groupInfo = groupInfo & ", " & formatS(evaluatorCount,"360","360's")
	
	groupInfo = groupInfo & ", Total: " & formatS(asiCount+oasiCount+assetCount+evaluatorCount,"Inventory","Inventories")
	groupInfo = groupInfo & "<br>&nbsp;<br><b>Date data collected:</b> " & dateCollected
	groupInfo = groupInfo & "&nbsp;&nbsp;&nbsp;&nbsp;<b>Date closed:</b> " & dateClosedText
	groupInfo = groupInfo & "<br>&nbsp;"
	
'	if emailReport then groupInfo = groupInfo & "<br>Username and password: " & userName & " / " & password
'	if emailReport then groupInfo = groupInfo & "<br><b>Notes:</b> " & notes 

	if extraLogInfo <> "" then groupInfo = groupInfo & "<br>" & extraLogInfo
	if activeAsiHtml <> "" then groupInfo = groupInfo & "<br>" & activeAsiHtml
	if activeOasiHtml <> "" then groupInfo = groupInfo & "<br>" & activeOasiHtml
	if activeAssetHtml <> "" then groupInfo = groupInfo & "<br>" & activeAssetHtml
	if resultsAccessHtml <> "" then groupInfo = groupInfo & "<br>" & resultsAccessHtml
	groupInfo = groupInfo & "</td></tr>" & chr(10)

'	+++++	End same code on tools/reports_group_summary.asp and admin/groups_display.asp
'	+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

'	Email report form fields
	formSubmitted = checkNull(Request.Form("formSubmitted"),"t/f") ' functions_formatting
	defaultSingleEmailSubject = "ASI group " & groupCode & " activity status"' & application("domainName")
	singleEmailSubject = defaultSingleEmailSubject
	singleEmail = leaderEmail
	sortBy = "dateAdded"
	if formSubmitted then ' get form fields
		singleEmail = checkNull(Request.Form("singleEmail"),"memo")
		singleEmailSubject = checkNull(Request.Form("singleEmailSubject"),"memo")
		singleEmailBody = checkNull(Request.Form("singleEmailBody"),"memo")
		if isNull(singleEmailSubject) or singleEmailSubject = "" then singleEmailSubject = defaultSingleEmailSubject
		
		emailReport = checkNull(Request.Form("emailReport"),"t/f") ' functions_formatting
		sortBy = Request.Form("sortBy")
		
	end if ' emailReport
	
	select case sortBy
		case "lastName"
			orderBy = " ORDER BY lastName ASC"
		
		case else ' "dateAdded"
			orderBy = " ORDER BY dateAdded DESC"
	end select
	
'	Response.Write("<br>session(memberID) = " & session("memberID") )
	
	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_reports_group.gif' alt='Group Summary Report' width='18' height='18' border='0'>"
'	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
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
			if Request.QueryString("type") <> "print" then ' display 'printer friendly' link
				Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & formOptionsHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())
%>
				<table width="650px" height="auto">
                <tr>
                <td align="right"><a href="<%=frameName%>.asp?type=print&amp;gc=<%=groupCode%>" target="_blank"><img src="../images/system/icon_printer_friendly.png" border="0"></a>
                </td></tr></table>
                
<%
			end if

%>


<table border="0" cellpadding="0" cellspacing="0" width="644">
  <tr>
	<td colspan="<%=colspan%>">
<%
'	+++++	Set up html block html
'	Add basePageTitle, pageTitle and pageIconHtml
	reportPageTitle = reportPageTitle & "<tr class='heading1'>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td height='26'>" & basePageTitle & pageTitle & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td align='right'>" & pageIconHtml & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "</tr>" & chr(10)
	reportPageTitle = getBlockHtmlOpenTable(emailTableWidth,"tableStyle1a") & reportPageTitle & getBlockHtmlCloseTable()' & "&nbsp;"
	
	autoEmailSubject = application("companyInitials") & " group " & groupCode & " status report"
	
	completeReportPage = "" ' reset.  Will contain all report data in html form
	block1Data = "" ' Group log info
	block2Data = "" ' ASI info
	block3Data = "" ' OASI info
	block4Data = "" ' ASSET info
	block5Data = "" ' Composite info
	block6Data = "" ' Close group link
	block7Data = "" ' 360 evaluator info

	rCount = 0 ' define global variable
	
'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block1Data, group log and leader info
	block1Data = getBlockHtmlOpenTable(emailTableWidth,"") & groupInfo & getBlockHtmlCloseTable()' & "&nbsp;"

'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block2Data, ASI info
	block2Data = createBlock("13R",emailTableWidth,emailColSpan)
	if rCount = 0 then block2Data = ""
	
'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block3Data, OASI info
	block3Data = createBlock("13O",emailTableWidth,emailColSpan)
	if rCount = 0 then block3Data = ""
	
'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block4Data, ASSET info
	block4Data = createBlock("13A",emailTableWidth,emailColSpan)
	if rCount = 0 then block4Data = ""

'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block5Data, composites info
	block5Data = createBlock("13C",emailTableWidth,emailColSpan)
	if rCount = 0 then block5Data = ""

'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block7Data, 360 evaluators
	block7Data = createBlock("13E",emailTableWidth,emailColSpan)
	if rCount = 0 then block7Data = ""

'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block6Data, Extra Links
	block6Data = ""
'	resource center link
	if emailReport or autoCreate then ' display in emailed report only to not confuse asi admins
		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
		block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/system/icon_system_intranet.gif' width='18' height='18'>&nbsp;<a href='" & getUrl() & application("cartFolder") & "/account_login.asp' class='linkMed'>Click here to log in to ASI Certified Practitioners' Resource Center</a>."
		block6Data = block6Data & "</td></tr>" & chr(10)
'		View current summary report link
'		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
'		block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/system/icon_system_reports_group.gif' alt='Group Summary Report' width='18' height='18'>&nbsp;<a href='" & getUrl() & application("cartFolder") & "/account_login.asp?task=groups&gc=" & groupCode & "' class='linkMed'>Click here to view the current group " & groupCode & " summary report</a>."
'		block6Data = block6Data & "</td></tr>" & chr(10)
'		Email current summary report link
'		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
'		block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & application("cartFolder") & "/account_login.asp?task=current&gc=" & groupCode & "' class='linkMed'>Click here to email the current group " & groupCode & "<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;summary report directly to " & leaderEmail & "</a>."
'		block6Data = block6Data & "</td></tr>" & chr(10)
'		Close group link
		if not isDate(dateClosed) then
'			block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
'			block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;When data has been gathered from all participants <a href='" & getUrl() & application("cartFolder") & "/account_login.asp?task=close&gc=" & groupCode & "' class='linkMed'>click here to close this group</a> and notify the Institute that you are ready to receive results and graphs."
'			block6Data = block6Data & "</td></tr>" & chr(10)
		end if
	end if ' emailReport

	if Request.QueryString("type") <> "print" then ' display 'printer friendly' link
'		+++++	FAQ link
'		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
'		block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & "instruments/faq_asi.asp' class='linkMed'>Answers to Frequently Asked Questions can be found here</a>."
'		block6Data = block6Data & "</td></tr>" & chr(10)

'		Web based 'simple' instructions link
		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
		block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & "instruments/usingtheASI.asp' class='linkMed'>Simple web site based instructions for using an ASI Inventory</a>."
		block6Data = block6Data & "</td></tr>" & chr(10)
			
'		Inventory help document
		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
		block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & application("documentsFolder") & "/instructions_for_taking_inventories.pdf' class='linkMed'>Detailed instructions for using an ASI Inventory</a>. (Adobe .pdf format)"
		block6Data = block6Data & "</td></tr>" & chr(10)

'		ASI help link
'		if activeAsi then
	'		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
	'		block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & application("documentsFolder") & "/instructions_for_taking_asi.pdf' class='linkMed'>Instructions for taking the ASI can be found here</a>. (Adobe .pdf format)"
	'		block6Data = block6Data & "</td></tr>" & chr(10)
'		end if
'		OASI help link
'		if activeOasi then
	'		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
	'		block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & application("documentsFolder") & "/instructions_for_taking_oasi.pdf' class='linkMed'>Instructions for taking the OASI can be found here</a>. (Adobe .pdf format)"
	'		block6Data = block6Data & "</td></tr>" & chr(10)
'		end if
'		ASSET help link
'		if activeAsset then
	'		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
	'		block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & application("documentsFolder") & "/instructions_for_taking_asset.pdf' class='linkMed'>Instructions for taking the ASSET can be found here</a>. (Adobe .pdf format)"
	'		block6Data = block6Data & "</td></tr>" & chr(10)
'		end if
'		Results help link
'		if resultsAccess then
'			block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
'			block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & application("cartFolder") & "/account_login.asp?task=pass&gc=" & groupCode & "' class='linkMed'>Send a group participant instructions for viewing and printing their results</a>."
'			block6Data = block6Data & "</td></tr>" & chr(10)
'		end if	
	end if ' print
	block6Data = getBlockHtmlOpenTable(emailTableWidth,"") & getBlockCrLfHtml(subColSpan) & block6Data & getBlockHtmlCloseTable()' & "&nbsp;"
	
'	+++++++++++++++++++++++++++++++++++++++
'	+++++	Create report options form html for admin page
	reportFormOpenHtml =					  "<form method='post' action='" & frameName & ".asp?gc=" & groupCode & "' name='reportForm' id='reportForm'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='formSubmitted' value='true'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='emailReport' value='false'>" & chr(10)
		
	reportFormCloseHtml = "</form>" & chr(10)

'	+++++	Create email report to an address form html for admin page
	formOptionsHtml =					"<tr>" & chr(10)
	formOptionsHtml = formOptionsHtml & "  <td colspan='" & colSpan & "'>"	
	formOptionsHtml = formOptionsHtml & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;To create a report that is sorted by different criteria,<br>&nbsp;&nbsp;&nbsp;&nbsp;select the proper option below then <a href='javascript:document.reportForm.submit();' class='linkMed'>click here to create a new report</a>."
	
	formOptionsHtml = formOptionsHtml & "<br><input type='radio' name='sortBy' value='dateAdded'"
	if sortBy = "dateAdded" then formOptionsHtml = formOptionsHtml & " checked"
	formOptionsHtml = formOptionsHtml & "'>&nbsp;Sort by date"
	
	formOptionsHtml = formOptionsHtml & "<br><input type='radio' name='sortBy' value='lastName'"
	if sortBy = "lastName" then formOptionsHtml = formOptionsHtml & " checked"
	formOptionsHtml = formOptionsHtml & "'>&nbsp;Sort by participant name"
	
	formOptionsHtml = formOptionsHtml & "  <br>&nbsp;<br></td>" & chr(10)
	formOptionsHtml = formOptionsHtml & "</tr>" & chr(10)
'	formOptionsHtml = formOptionsHtml & getBlockCrLfHtml(colSpan)

'	+++++	Create email report to an address form html for admin page
	emailFormHtml = makeEmailFormHtml(ID,frameName,emailColSpan,singleEmail,singleEmailSubject,singleEmailBody) ' functions_formatting

	
'	+++++++++++++++++++++++++++++
'	+++++	Create html for all pages
	completeReportPage = block1Data & block2Data & block3Data & block4Data & block5Data & block7Data & block6Data
	
	if emailReport then ' email report to a single email address
		if not isNull(parseEmail(singleEmail)) then	' valid email address ' ssi/functions_formatting		
			if isNull(singleEmailSubject) then singleEmailSubject = defaultSingleEmailSubject

			singleEmailBodyHtml =						"<tr>" & chr(10)
			singleEmailBodyHtml = singleEmailBodyHtml & "  <td colspan='" & emailColSpan & "'>&nbsp;<br>" & parseCR(singleEmailBody) & "<br>&nbsp;</td>" & chr(10)
			singleEmailBodyHtml = singleEmailBodyHtml & "</tr>" & chr(10)
			if isNull(singleEmailBody) then singleEmailBodyHtml = ""

'			+++++	Assemble page to email
			htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & singleEmailBodyHtml & getBlockHtmlCloseTable() & completeReportPage & getBlockHtmlFooter()
'			htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & singleEmailBodyHtml & getBlockHtmlCloseTable() & addFrame( completeReportPage,emailTableWidth,"#eeeeee",true) & getBlockHtmlFooter()
'			Response.Write ( htmlEmailMessage )
		
'			+++++	Email report to single email address
			if sendEmail(singleEmail, Application("mainEmail"),singleEmailSubject,htmlEmailMessage,0) then msgCode = 2 ' report emailed ' ssi/functions_formatting
'			+++++	Email copy of report to the site admin
'			call sendEmail(application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting
	'		call sendEmail(application("mainEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting

			else
				msgCode = 1 ' not valid email address
		end if
	end if

'	+++++	Prepare status messages
	select case msgCode
		case "1"
			msgText = "Please enter a valid email address to send this report to.<br>&nbsp;"
		case "2"
			msgText = "The report has been emailed to " & singleEmail & " <font color='#009900'>successfully</font>.<br>&nbsp;"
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
		autoEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & completeReportPage & getBlockHtmlFooter()
'		Response.Write ( autoEmailMessage )

'		+++++	Email copy of report to the site admin
	'	call sendEmail(application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'		call sendEmail(application("mainEmail"), makeValidEmail(singleEmail),singleEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'		call sendEmail("hfraschetti@earthlink.net", Application("adminEmail"),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting

		if task = "current" then ' leader requested single email
'			+++++	Email report to single email address
			msgCode = 1
			if not isNull(parseEmail(leaderEmail)) then
				if sendEmail(leaderEmail, Application("mainEmail"),singleEmailSubject,autoEmailMessage,0) then msgCode = 2 ' report emailed ' ssi/functions_formatting
	
		'		call sendEmail(application("adminEmail"), leaderEmail,autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
				if msgCode = 2 then Response.Redirect("group_menu.asp?msgCode=1")
			end if
		end if
		
		Response.Write("Group " & groupCode & " summary report created") ' scheduled task run response message

		else ' display page in browser with extra report options 
			Response.Write(reportPageTitle & completeReportPage & getBlockCrLfHtml(colSpan))
			
			if Request.QueryString("type") <> "print" then ' display 'printer friendly' link
				Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & formOptionsHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())
%>
				<a href="<%=frameName%>.asp?type=print&amp;gc=<%=groupCode%>" target="_blank"><img src="../images/system/icon_printer_friendly.png" border="0"></a>
<%
			end if
	end if
	
%>
	</td>
  </tr>
</table>


<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
<%
	function showOnePlace(value) ' turns 5 into 5.0
		if value = "" or isNull(value) then value = 0
		if isNumeric(value) then showOnePlace = formatNumber(value,1,-1,0)
	end function
	
	function createBlock(subLblVersion,subTableWidth,subColSpan)
		createBlock = "<tr>" & chr(10)
		createBlock = createBlock & "<td width='60'></td>" & chr(10)
		createBlock = createBlock & "<td width='50'></td>" & chr(10)
		createBlock = createBlock & "<td width='200'></td>" & chr(10)
		createBlock = createBlock & "<td width='" & subTableWidth-490 & "'></td>" & chr(10)
		createBlock = createBlock & "<td width='140'></td>" & chr(10)
		createBlock = createBlock & "<td width='20'></td>" & chr(10)
		createBlock = createBlock & "<td width='20'></td></tr>" & chr(10)
		createBlock = createBlock & "</tr>" & chr(10)
		
		rCount = 0
		mCount = 0
		fCount = 0
		uCount = 0
			
		select case subLblVersion
			case "13R"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#9999cc" ' Use an ASI as the default
				lblInitials = "ASI"
				lblText = "Individual Inventory (ASI)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13R' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
				
			case "13O"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#99ff99"
				lblInitials = "OASI"
				lblText = "Organizational Inventory (OASI)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13O' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
	
			case "13E"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				inventoryColor = application("graphColor360")
				lblInitials = "Evaluator"
				lblText = "Evaluator Inventory (13EM/13EF)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND (lblVersion = '13EM' OR lblVersion = '13EF') AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
			
			case "13A"
				lblTypeCode = "A" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#ffcc99"
				lblInitials = "ASSET"
				lblText = "Situational Evaluation Technique (ASSET)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.phoneNum "
				fromSQL = "FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13A' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, assetConn, 0,1
					
			case "13C"
				lblTypeCode = "C" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#999999"
				lblInitials = "Composite"
				lblText = "Database Composite"
				selectSQL = "SELECT composites.lblVersion, composites.activeRecord, composites.compositeID, composites.title, composites.dateAdded AS lblDate "', composites.phoneNum "
				fromSQL = "FROM composites "
				whereSQL = "WHERE composites.groupCode=" & groupCode & " AND lblVersion = '13C' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & " ORDER BY dateAdded DESC" ' orderBy
				rsDB.Open SQL, comConn, 0,1
				
			case else
'				Error
			
		end select
		
		if not rsDB.EOF and not rsDB.BOF then ' records found
			lblVersion = rsDB("lblVersion") ' 13R (ASI), 13O (OASI), 13A ASSET, 13F,13M,13G, 13FO, 13MO, 13GO, 13C db comp.
			
			rowFormat = "tableFont"
			while not rsDB.EOF ' display records
				emailLink = "&nbsp;"
				phoneNum = "&nbsp;"
				lblDate = setDate(rsDB("lblDate"))
			
				if lblVersion = "13C" then 
					ID = rsDB("compositeID")
					fullName = rsDB("title")
					personalPrivacy = false ' default for composites
					else
						ID = rsDB("ID")
						firstName = rsDB("firstName")
						lastName = rsDB("lastName")
						if isNull(firstName) and isNull(lastName) then firstName = "No name on file"
						fullName = firstName & "&nbsp;" & lastName
						if sortBy = "lastName" then fullName = lastName & ", " & firstName
						
						email = rsDB("email")
						if email <> "" and not isNull(email) and email <> " " then
							emailLink = "<a href='mailto:" & email & "?subject=The Achieving Styles Inventory' class='tableLink'>" & email & "</a>"
						end if
						phoneNum = rsDB("phoneNum")
						
						personalPrivacy = rsDB("personalPrivacy")						
				end if
				
				if len(fullName) > 38 then fullName = left(fullName,37) & ".."
				if not(rsDB("activeRecord")) then fullName = "<strike>" & fullName & "</strike>"
				fullNameLink = "<a href='group_user_edit.asp?ID=" & ID & lblTypeCode & "' class='tableLink'>" & fullName & "</a>"
	
				if personalPrivacy then
					fullName = "Participant requested privacy"
					fullNameLink = "Participant requested privacy"
					if email <> "" and not isNull(email) and email <> " " then emailLink = "private"
					if phoneNum <> "" and not isNull(phoneNum) and phoneNum <> " " then phoneNum = "private"
				end if
				
				if lblVersion <> "13A" and lblVersion <> "13C" then
					theAge = rsDB("age")
					theSex = rsDB("sex")
					comEdu = rsDB("completed_education")
				end if
							
				if theSex = "1" then
					theSex = "M"
					mCount = mCount + 1
					else
						if theSex = "2" then
							theSex = "F"
							fCount = fCount + 1
							else
								theSex = "U"
								uCount = uCount + 1
						end if
				end if
				
				if not isNull(lastName) then lastName = replace(lastName," ","_")
				if isNull(lastName) then lastName = ""
				
'				Response.Write("<br>lastName= " & lastName )
'				Response.Write("<br>urlencode= " & server.URLEncode(lastName) )
'				Response.Flush
			
'				Prepare display and link settings - use an ASI				
		'		recDisplay = "&nbsp;"
				graphLink = "&nbsp;"
				printLink = "&nbsp;"
				lblType = ""
				
				select case lblVersion ' update any links or images
					case "13A"
						fullName = rsDB("assetTitle")
						fullName = "<font color='#663300'>" & fullName & "</font>"
						
		'				recDisplay = "asset_edit.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						lblType = "A"
					
					case "13C"
		'				recDisplay = "composites_db_edit.asp?compositeID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "C'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						printLink = "<a href='../instruments/results.asp?passLevel=dbCompResults&view=true&ID=" & ID & "&lastName=" & lastName & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						lblType = "C"
						
					case "13G","13F","13M","13GO","13FO","13MO"
						fullName = "<font color='#666666'>" & fullName & "</font>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ng=" & groupCode & "&lbl=" & lblVersion & "'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						lblType = "C"
					
					case "13EG","13EF"
			'			fullName = "<font color='#666666'>" & fullName & "</font>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						lblType = "E"
					
			'			subGraphVersion = "Group Evaluator Composite"
			'			extraWhereSql = " AND (lblVersion='13EM' OR lblVersion='13EF')" ' calculate composite
			'			subPrintIcon = "&nbsp;"
			
				
					case "13O"
'						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
				'		graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='" & getServerImageUrl() & "images/system/icon_system_oasi.gif' width='18' height='18' border='0'></a>"
		'				recDisplay = "inventory_display.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_male.gif' width='18' height='18' border='0'></a>" ' male
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_female.gif' width='18' height='18' border='0'></a>" ' female
						printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
				
					
					case else ' 13R
		'				recDisplay = "inventory_display.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>" ' male
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>" ' female
						printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
				
				end select
				
				if not rsDB("activeRecord") then fullName = "<strike>" & fullName & "</strike>"
				if personalPrivacy then
'					recDisplay = "&nbsp;"
					graphLink = "&nbsp;"
					printLink = "&nbsp;"
				end if
				
'				Do not display graph and print icons on emailed report, auto report, or if printer friendly version
				if emailReport or autoCreate or Request.QueryString("type") = "print" then
					graphLink = "&nbsp;"
					printLink = "&nbsp;"
				end if
				
'				+++++  Create list of records block
				createBlock = createBlock & "<tr class='" & rowFormat & "'>" & chr(10)
			'	createBlock = createBlock & "<td>" & ID & lblType & "</a>&nbsp;</td>" & chr(10)' ID
				createBlock = createBlock & "<td height='18' align='right'>" & lblDate & "&nbsp;</td>" & chr(10)' date
				createBlock = createBlock & "<td>&nbsp;&nbsp;" & theSex & theAge & "</td>" & chr(10)' sex / age
			'	createBlock = createBlock & "<td>" & comEdu & "&nbsp;&nbsp;</td>" & chr(10)' education
				createBlock = createBlock & "<td>&nbsp;" & fullNameLink & "</td>" & chr(10)' name
				createBlock = createBlock & "<td>" & emailLink & "&nbsp;</td>" & chr(10)' date
				createBlock = createBlock & "<td align='right'>" & phoneNum & "&nbsp;</td>" & chr(10)' date
				createBlock = createBlock & "<td>" & graphLink & "</td>" & chr(10)' date
				createBlock = createBlock & "<td>" & printLink & "</td>" & chr(10)' date
				createBlock = createBlock & "</tr>" & chr(10)
				
				rsDB.MoveNext
				rCount = rCount + 1
				
				if rowFormat = "tableFont" then
					rowFormat = "tableFont2"
					else
						rowFormat = "tableFont"
				end if
			wend
			createBlock = createBlock & getBlockDivHtml(subTableWidth-20,subColSpan)
'			Add group count info to bottom of list of records
			createBlock = createBlock & "<tr><td colspan='" & subColSpan & "'>&nbsp;<font color='#663300'>" & formatS(rCount,lblInitials & " inventory is",lblInitials & " inventories are") & " in this group. (" & formatS(fCount,"female","females") & ", " & formatS(mCount,"male","males") & ", " & formatS(uCount,"undef.","undefs.") & ")</td></tr>" & chr(10)
		end if
		rsDB.Close
	
'		Prepare heading with counter for the top of the list of records
		subBlockHeading = getBlockCrLfHtml(subColSpan) & getBlockHtmlOpenTable(subTableWidth,"tableFont")
		subBlockHeading = subBlockHeading & "<tr class='heading1'>" & chr(10)
		subBlockHeading = subBlockHeading & "  <td class='tableStyle2aDiv' height='26' colspan='" & subColSpan-1 & "'>" & formatS(rCOunt,lblText & "&nbsp;Record",lblText & "&nbsp;Records") & "</td>" & chr(10)
		subBlockHeading = subBlockHeading & "  <td class='tableStyle2aDiv' align='right' width='80'><img src='" & getServerImageUrl() & "images/system/icon_system_" & lCase(lblInitials) & ".gif' width='18' height='18' border='0'></td>" & chr(10)
		subBlockHeading = subBlockHeading & "</tr>" & chr(10)
		subBlockHeading = subBlockHeading & getBlockHtmlCloseTable & chr(10)
		if rCount > 0 then
			frameSetup = getBlockHtmlOpenTable(subTableWidth,"tableFont")
			frameSetup = frameSetup & "<tr>" & chr(10)
			frameSetup = frameSetup & "  <td valign='middle' width='20px' bgcolor='" & inventoryColor & "'><img src='" & getServerImageUrl() & "images/text_" & lblInitials & ".gif' border='0'></td>" & chr(10) ' colored column
			frameSetup = frameSetup & "  <td colspan='" & subColSpan & "' width='" & subTableWidth-20 & "'>" & chr(10)
			frameSetup = frameSetup & getBlockHtmlOpenTable(subTableWidth-20,"tableFont")'  <table class='tableFont' border='0' cellpadding='0' cellspacing='0' width='100%'>" & chr(10)
			frameSetup = frameSetup & createBlock & chr(10)
			frameSetup = frameSetup & getBlockHtmlCloseTable & chr(10)
			frameSetup = frameSetup & "  </td>" & chr(10)
			frameSetup = frameSetup & "</tr>" & chr(10)
			frameSetup = frameSetup & getBlockDivHtml(subTableWidth,subColSpan)
			frameSetup = frameSetup & getBlockHtmlCloseTable & chr(10)
			createBlock = frameSetup
		end if
		
		createBlock = subBlockHeading & createBlock
	end function

%>
