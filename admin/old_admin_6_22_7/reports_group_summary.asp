<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com
'	Component ver 1.1 H1 5/4/2006

	Response.Buffer = true

'	This page is created as an ASP variable which allows these functions:
'	1)	Page create through the autoCreate server scheduled task:
'		(page data assembled and emailed automatically)
'	2)	Page viewed by administrator:
'		(page data assembled and displayed with search and email options)
'	3)	Page emailed by administrator:
'		(page data assembled, extra text added, emailed and then display page with status message and search and email options)

'	Set this page as a scheduled task to run sunday mornings at 1:00 am

	autoCreate = false ' use true for testing
	task = Request.QueryString("task")
	if task = "auto" then
		autoCreate = true
		else
			if not session("passAccess") then Response.Redirect("login.asp?task=logout")
	end if

'	function in this page:
'	showOnePlace()
'	createBlock()

	groupCode = Request.QueryString("gc")
	if groupCode = "" or not isNumeric(groupCode) then Response.Redirect("inventory.asp?msgCode=9&searchText=" & groupCode)
	
	session("menuGroupCode") = groupCode
	onLoadMenu = "parent.nav.document.menuGroupCode.searchText.value='" & groupCode & "';"

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->
	
<%
'	+++++	Define page vars
	frameName = "reports_group_summary"
	tableWidth = 640
	colSpan = 5
	
	emailTableWidth = tableWidth
	emailColSpan = colSpan
	
	pageSingle = "group"
	pageMultiple = "groups"
	
	pageTitle = "Group " & groupCode & " Summary"
'	basePageTitle = "<a href='../kb/menu_inventory.asp' class='linkHeading'>Inventories:</a>&nbsp;"
	basePageTitle = "<a href='reports.asp' class='linkHeading'>Reports:</a>&nbsp;"
	
'	Test for group leader access permission
'	if not session("adminAccess") and cStr(groupCode) <> cStr(session("groupCode")) then Response.Redirect("menu_group_leader.asp?msgCode=1")

'	+++++	common html blocks
	iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
	iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
'	+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	Get group log info : groupCode variable is always set
'	+++++	Same code on reports_group_summary.asp and groups_display.asp
	SQL = "SELECT info.* FROM info WHERE groupCode=" & groupCode
	rsDB.Open SQL,logConn,0,1
	if not rsDB.BOF and not rsDB.EOF then
		groupName = rsDB("groupName")
			
		activeRecord = rsDB("activeRecord") ' This record will be used by all admin area features
			
		dateCollected = rsDB("dateCollected")
		if not isDate(dateCollected) then dateCollected = "N/A"
		if isNull(dateCollected) then dateCollected = "N/A"
			
		dateClosed = rsDB("dateClosed")
		if not isDate(dateClosed) then dateClosed = "N/A"
		if isNull(dateClosed) then dateClosed = "N/A"
		if dateClosed = "N/A" and activeRecord then dateClosed = "<font color='#009900'>Group currently open</font>"
			
'		dateAdded = rsDB("dateAdded")
'		if not isDate(dateAdded) then dateAdded = "N/A"
'		if isNull(dateAdded) then dateAdded = "N/A"

		groupName = rsDB("groupName")
		
		userName = rsDB("userName")
		if isNull(userName) or userName = "" then userName = "N/A"
		password = rsDB("password")
		if isNull(password) or password = "" then password = "N/A"
		
		leaderName = rsDB("leaderName")
		if isNull(leaderName) or leaderName = "" then leaderName = "No leader name on file"
		
		leaderEmail = rsDB("leaderEmail")
		leaderPhone = rsDB("leaderPhone")
		
		notes = rsDB("notes")
		if isNull(notes) or notes = "" then notes = "N/A"
			
		activeAsiHtml = ""
		if rsDB("asiAllowed") then activeAsiHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the ASI Inventory online"
		
		activeOasiHtml = ""
		if rsDB("oasiAllowed") then activeOasiHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the OASI Inventory online"
		
		activeAssetHtml = ""
		if rsDB("assetAllowed") then activeAssetHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the ASSET Inventory online"
			
		resultsAccessHtml = ""
		if rsDB("resultsAccess") then resultsAccessHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> view their Inventory results online"
		
		asiCount = rsDB("asiCount")
		asiCountM = rsDB("asiCountM")
		asiCountF = rsDB("asiCountF")
		asiCountU = rsDB("asiCountU")
		oasiCount = rsDB("oasiCount")
		assetCount = rsDB("assetCount")
		expectedUsers = rsDB("expectedUsers")

		formUsed = rsDB("formUsed")
		coverSheet = rsDB("coverSheet")
		extraDemog = rsDB("extraDemog")
		codeSheet = rsDB("codeSheet")
		printoutFile = rsDB("printoutFile")
		
		extraLogInfo = ""
		if not isNull(formUsed) then extraLogInfo = extraLogInfo & "Form used: " & formUsed & ", "
		if coverSheet then extraLogInfo = extraLogInfo & "Cover Sheet on file, "
		if extraDemog then extraLogInfo = extraLogInfo & "Extra demographics on file, "
		if codeSheet then extraLogInfo = extraLogInfo & "Code Sheet on file, "
		if printoutFile then extraLogInfo = extraLogInfo & "Print out on file"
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
	groupInfo = groupInfo & "<b>Group Name:</b> " & groupName
	groupInfo = groupInfo & "<br><b>Group Leader Info:</b> " & leaderName
	if leaderEmail <> "" then groupInfo = groupInfo & ", " & leaderEmail
	if leaderPhone <> "" then groupInfo = groupInfo & ", " & leaderPhone
	groupInfo = groupInfo & "<br>" & formatS(asiCount,"ASI","ASI's") & " (" & asiCountM & "M|" & asiCountF & "F|" & asiCountU & "U)"
	groupInfo = groupInfo & ", " & formatS(oasiCount,"OASI","OASI's")
	groupInfo = groupInfo & ", " & formatS(assetCount,"ASSET","ASSET's")
	if expectedUsers > 0 then groupInfo = groupInfo & " | Expected users: " & expectedUsers
	groupInfo = groupInfo & "<br><b>Date data collected:</b> " & dateCollected
	groupInfo = groupInfo & "&nbsp;&nbsp;&nbsp;&nbsp;<b>Date group closed:</b> " & dateClosed
'	if emailReport then groupInfo = groupInfo & "<br>Username and password: " & userName & " / " & password
'	if emailReport then groupInfo = groupInfo & "<br><b>Notes:</b> " & notes 

	if extraLogInfo <> "" then groupInfo = groupInfo & "<br>" & extraLogInfo
	if activeAsiHtml <> "" then groupInfo = groupInfo & "<br>" & activeAsiHtml
	if activeOasiHtml <> "" then groupInfo = groupInfo & "<br>" & activeOasiHtml
	if activeAssetHtml <> "" then groupInfo = groupInfo & "<br>" & activeAssetHtml
	if resultsAccessHtml <> "" then groupInfo = groupInfo & "<br>" & resultsAccessHtml
	groupInfo = groupInfo & "</td></tr>" & chr(10)

'	+++++	End same code on reports_group_summary.asp and groups_display.asp
'	+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

'	Email report form fields
	formSubmitted = checkNull(Request.Form("formSubmitted"),"t/f") ' functions_formatting
	defaultSingleEmailSubject = "ASI group " & groupCode & " activity status"' & application("domainName")
	singleEmailSubject = defaultSingleEmailSubject
	singleEmail = leaderEmail
	if formSubmitted then ' get form fields
		singleEmail = checkNull(Request.Form("singleEmail"),"memo")
		singleEmailSubject = checkNull(Request.Form("singleEmailSubject"),"memo")
		singleEmailBody = checkNull(Request.Form("singleEmailBody"),"memo")
		if isNull(singleEmailSubject) or singleEmailSubject = "" then singleEmailSubject = defaultSingleEmailSubject
		
		emailReport = checkNull(Request.Form("emailReport"),"t/f") ' functions_formatting
	end if ' emailReport
		
	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_reports.gif' width='18' height='18' border='0'>"
'	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 320px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 320px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoadMenu%>" background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table border='0' cellpadding='0' cellspacing='0' width='100%'>
  <tr>
	<td colspan='<%=colspan%>'>
<%
'	+++++	Set up html block html
'	Add basePageTitle, pageTitle and pageIconHtml
	reportPageTitle = reportPageTitle & "<tr class='heading1'>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td height='26'>" & basePageTitle & pageTitle & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td align='right'>" & pageIconHtml & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "</tr>" & chr(10)
	reportPageTitle = getBlockHtmlOpenTable(emailTableWidth,"tableStyle1a") & reportPageTitle & getBlockHtmlCloseTable()' & "&nbsp;"
	
	autoEmailSubject = application("companyInitials") & " group " & groupCode & " activity status"
	
	completeReportPage = "" ' reset.  Will contain all report data in html form
	block1Data = "" ' Group log info
	block2Data = "" ' ASI info
	block3Data = "" ' OASI info
	block4Data = "" ' ASSET info
	block5Data = "" ' Composite info

'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block1Data, group log and leader info
	block1Data = getBlockHtmlOpenTable(emailTableWidth,"") & groupInfo & getBlockHtmlCloseTable()' & "&nbsp;"

'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block2Data, ASI info
	block2Data = createBlock("13R",emailTableWidth,emailColSpan)
	
'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block3Data, OASI info
	block3Data = createBlock("13O",emailTableWidth,emailColSpan)
	
'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block4Data, ASSET info
	block4Data = createBlock("13A",emailTableWidth,emailColSpan)

'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block5Data, composites info
	block5Data = createBlock("13C",emailTableWidth,emailColSpan)

'	+++++++++++++++++++++++++++++++++++++++
'	+++++	Create report options form html for admin page
	reportFormOpenHtml =					  "<form method='post' action='" & frameName & ".asp?gc=" & groupCode & "' name='reportForm' id='reportForm'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='formSubmitted' value='true'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='emailReport' value='false'>" & chr(10)
		
	reportFormCloseHtml = "</form>" & chr(10)

'	+++++	Create email report to an address form html for admin page
	emailFormHtml = makeEmailFormHtml(ID,frameName,emailColSpan,singleEmail,singleEmailSubject,singleEmailBody) ' functions_formatting

'	+++++++++++++++++++++++++++++
'	+++++	Create html for all pages
	completeReportPage = block1Data & block2Data & block3Data & block4Data & block5Data
	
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
			call sendEmail(application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting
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
	
	if autoCreate then ' do scheduled task 

'		+++++	Assemble page to email
		autoEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & completeReportPage & getBlockHtmlFooter()
'		autoEmailMessage = getBlockHtmlHead() & addFrame(getBlockHtmlOpenTable(emailTableWidth,"") & completeReportPage & getBlockHtmlCloseTable(),emailTableWidth,"#eeeeee",true) & getBlockHtmlFooter()
'		Response.Write ( autoEmailMessage )

'		+++++	Email copy of report to the site owner and admin
	'	call sendEmail(application("mainEmail"), Application("adminEmail"),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
	'	call sendEmail("hfraschetti@earthlink.net", Application("adminEmail"),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
		call sendEmail(application("adminEmail"), Application("mainEmail2"),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting

		Response.Write("Group " & groupCode & " summary report created") ' scheduled task run response message

		else ' display page in browser with extra report options 
			Response.Write(reportPageTitle & completeReportPage & getBlockCrLfHtml(colSpan) & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & newDateFormHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())
'			Response.Write(addFrame( completeReportPage,emailTableWidth,"#eeeeee",false) & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & newDateFormHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())
	end if
	
	set rsDB = Nothing
%>
	</td>
  </tr>
</table>
</center></div>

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
		createBlock = createBlock & "<td width='" & subTableWidth-450 & "'></td>" & chr(10)
		createBlock = createBlock & "<td width='140'></td></tr>" & chr(10)
		
		rCount = 0
		mCount = 0
		fCount = 0
		uCount = 0

		orderBy = " ORDER BY lastName"
		sortBy = "lastName"
	
		select case subLblVersion
			case "13R"
				inventoryColor = "#9999cc" ' Use an ASI as the default
				lblInitials = "ASI"
				lblText = "Individual Inventory"
'				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13R'"' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
	
			case "13O"
				inventoryColor = "#99ff99"
				lblInitials = "OASI"
				lblText = "Organizational Inventory"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13O'"' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
	
			case "13A"
				inventoryColor = "#ffcc99"
				lblInitials = "ASSET"
				lblText = "ASSET"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.phoneNum "
				fromSQL = "FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13A'"' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL' & orderBy
				rsDB.Open SQL, assetConn, 0,1
	
			case "13C"
				inventoryColor = "#999999"
				lblInitials = "Composite"
				lblText = "Composite"
				selectSQL = "SELECT composites.lblVersion, composites.activeRecord, composites.compositeID, composites.title, composites.dateAdded AS lblDate "', composites.phoneNum "
				fromSQL = "FROM composites "
				whereSQL = "WHERE composites.groupCode=" & groupCode & " AND lblVersion = '13C'"' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL' & orderBy
				rsDB.Open SQL, comConn, 0,1
	
			case else
			
		end select
		
		if not rsDB.EOF and not rsDB.BOF then ' records found
			lblDate = setDate(rsDB("lblDate"))
			lblVersion = rsDB("lblVersion") ' 13R (ASI), 13O (OASI), 13A ASSET, 13F,13M,13G, 13FO, 13MO, 13GO, 13C db comp.
			
			rowFormat = "tableFont"
			while not rsDB.EOF ' display records
				emailLink = "&nbsp;"
				phoneNum = "&nbsp;"
				if lblVersion = "13C" then 
					ID = rsDB("compositeID")
					fullName = rsDB("title")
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
				end if
				
				if len(fullName) > 38 then fullName = left(fullName,37) & ".."
				
				if lblVersion <> "13A" and lblVersion <> "13C" then
					theAge = rsDB("age")
					theSex = rsDB("sex")
					comEdu = rsDB("completed_education")
				end if
							
				if theSex = "1" then
					theSex="M"
					mCount = mCount + 1
					else
						if theSex = "2" then
							theSex="F"
							fCount = fCount + 1
							else
								theSex="U"
								uCount = uCount + 1
						end if
				end if
				
				if not isNull(lastName) then lastName = replace(lastName," ","_")
			
'				Default display and link settings - use an ASI
'				recDisplay = "inventory_display.asp?ID=" & ID
'				printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & lastName & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
'				graphLink = "<a href='graph_setup.asp?ID=" & ID & "'><img src='" & getServerImageUrl() & "images/system/icon_system_asi.gif' width='18' height='18' border='0'></a>"
								
				lblType = ""
				select case lblVersion ' update any links or images
					case "13A"
						fullName = rsDB("assetTitle")
						fullName = "<font color='#663300'>" & fullName & "</font>"
						recDisplay = "asset_edit.asp?ID=" & ID
'						printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & lastName & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
'						graphLink = "<a href='graph_setup.asp?ID=" & ID & "A'><img src='" & getServerImageUrl() & "images/system/icon_system_asset.gif' width='18' height='18' border='0'></a>"
						lblType = "A"
					
					case "13C"
					'	fullName = rsDB("assetTitle")
					'	fullName = "<font color='#663300'>" & fullName & "</font>"
						recDisplay = "composites_db_edit.asp?compositeID=" & ID
'						printLink = ""'<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & lastName & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
'						graphLink = "<a href='graph_setup.asp?ID=" & ID & "C'><img src='" & getServerImageUrl() & "images/system/icon_system_composites_group.gif' width='18' height='18' border='0'></a>"
						lblType = "C"
					
					case "13O"
'						graphLink = "<a href='graph_setup.asp?ID=" & ID & "'><img src='" & getServerImageUrl() & "images/system/icon_system_oasi.gif' width='18' height='18' border='0'></a>"
		
					case "13G","13F","13M","13GO","13FO","13MO"
						fullName = "<font color='#666666'>" & fullName & "</font>"
'						graphLink = "<a href='graph_setup.asp?ID=" & ID & "C'><img src='" & getServerImageUrl() & "images/system/icon_system_composites_group.gif' width='18' height='18' border='0'></a>"
						lblType = "C"
				end select
				if not rsDB("activeRecord") then fullName = "<strike>" & fullName & "</strike>"
				
'				+++++  Create list of records block
				createBlock = createBlock & "<tr class='" & rowFormat & "'>" & chr(10)
			'	createBlock = createBlock & "<td>" & ID & lblType & "</a>&nbsp;</td>" & chr(10)' ID
				createBlock = createBlock & "<td height='18' align='right'>" & lblDate & "&nbsp;</td>" & chr(10)' date
				createBlock = createBlock & "<td>&nbsp;&nbsp;" & theSex & theAge & "</td>" & chr(10)' sex / age
			'	createBlock = createBlock & "<td>" & comEdu & "&nbsp;&nbsp;</td>" & chr(10)' education
				createBlock = createBlock & "<td>&nbsp;" & fullName & "</td>" & chr(10)' name
				createBlock = createBlock & "<td>" & emailLink & "&nbsp;</td>" & chr(10)' date
				createBlock = createBlock & "<td align='right'>" & phoneNum & "&nbsp;</td>" & chr(10)' date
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
		subBlockHeading = subBlockHeading & "  <td class='tableStyle2aDiv' height='26' colspan='" & subColSpan-1 & "'>" & lblText & " Records (" & rCount & ")</td>" & chr(10)
		subBlockHeading = subBlockHeading & "  <td class='tableStyle2aDiv' align='right' width='80'><img src='" & getServerImageUrl() & "images/system/icon_system_" & lCase(lblInitials) & ".gif' width='18' height='18' border='0'></td>" & chr(10)
		subBlockHeading = subBlockHeading & "</tr>" & chr(10)
		subBlockHeading = subBlockHeading & getBlockHtmlCloseTable & chr(10)
		if rCount > 0 then
			frameSetup = getBlockHtmlOpenTable(subTableWidth,"tableFont")
			frameSetup = frameSetup & "<tr>" & chr(10)
			frameSetup = frameSetup & "  <td valign='middle' width='20' bgcolor='" & inventoryColor & "'><img src='" & getServerImageUrl() & "images/text_" & lblInitials & ".gif' border='0'></td>" & chr(10) ' colored column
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
