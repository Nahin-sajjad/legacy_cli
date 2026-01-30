<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com
		
	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")

	groupCode = Request.QueryString("groupCode")
	if groupCode = "" or not isNumeric(groupCode) then Response.Redirect("inventory.asp?msgCode=9&searchText=" & groupCode)
	
	session("menuGroupCode") = groupCode
	onLoadMenu = "parent.nav.document.menuGroupCode.searchText.value='" & groupCode & "';"

%>

<!--#include virtual='/ssi/dbconn.asp'-->
	
<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->
	
<%
'	+++++	Define page vars
	pageSingle = "group"
	pageMultiple = "groups"
	frameName = "groups_display"
	
	tableWidth = 640
	colSpan = 18
	
	emailTableWidth = 640
	emailColSpan = 18

	pageTitle = "Group " & groupCode & " Details:"
	basePageTitle = "<a href='../kb/menu_inventory.asp' class='linkHeading'>Inventories:</a>&nbsp;"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
	function showOnePlace(value) ' turns 5 into 5.0
		if value = "" or isNull(value) then value = 0
		if isNumeric(value) then showOnePlace = formatNumber(value,1,-1,0)
	end function
	
'	+++++	Set up sort for SQL SELECT: ver 2.0 5/1/2005
'	+++++	SortBy may be set by search criteria for SQL SELECT statement setup
	if Request.QueryString("sortBy") <> "" then sortBy = Request.QueryString("sortBy")' check for a sort by re-direct
	if Request.form("sortBy") <> "" then sortBy = Request.form("sortBy") ' check to see if submited thru searchForm first

	lowHigh = Request.form("lowHigh")
	if lowHigh = "" then lowHigh = Request.QueryString("lowHigh") ' check for a sort by re-direct
	if lowHigh = "" then lowHigh = "true"
	select case lowHigh
		case "true"
			sortOrder = "ASC"
		case "false"
			sortOrder = "DESC"
	end select
	
	select case sortBy
		case "ID"
			orderBy = " ORDER BY contact.ID " & sortOrder
		case "date"
			orderBy = " ORDER BY lblDate " & sortOrder
		case "sex"
			orderBy = " ORDER BY sex " & sortOrder & ", age DESC"
		case "age"
			orderBy = " ORDER BY age " & sortOrder
		case "edu"
			orderBy = " ORDER BY completed_education " & sortOrder
		case "lastName"
			orderBy = " ORDER BY lastName " & sortOrder
		case "cMean"
			orderBy = " ORDER BY cMean " & sortOrder
		case "intrinsic"
			orderBy = " ORDER BY style1 " & sortOrder
		case "competitive"
			orderBy = " ORDER BY style2 " & sortOrder
		case "power"
			orderBy = " ORDER BY style3 " & sortOrder
		case "personal"
			orderBy = " ORDER BY style4 " & sortOrder
		case "social"
			orderBy = " ORDER BY style5 " & sortOrder
		case "entrusting"
			orderBy = " ORDER BY style6 " & sortOrder
		case "collaborative"
			orderBy = " ORDER BY style7 " & sortOrder
		case "contributory"
			orderBy = " ORDER BY style8 " & sortOrder
		case "vicarious"
			orderBy = " ORDER BY style9 " & sortOrder
		case else
			orderBy = " ORDER BY contact.ID DESC"	
	end select

'	Test for group leader access permission
	if not session("adminAccess") and cStr(groupCode) <> cStr(session("groupCode")) then Response.Redirect("menu_group_leader.asp?msgCode=1")

'	+++++	common html blocks
	iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
	iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"
	extraCssHtml = "<style>.headings {	color: #006699;	background-color: ffffff; text-decoration: underline; font-size: 12px; font-family: Arial, Helvetica; font-weight: bold; }</style>"
		
'	+++++	Get group log info : groupCode variable is always set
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

'	Email report form fields
	formSubmitted = checkNull(Request.Form("formSubmitted"),"t/f") ' functions_formatting
	defaultSingleEmailSubject = "ASI group " & groupCode & " activity status"' & application("domainName")
	singleEmailSubject = defaultSingleEmailSubject
	singleEmail = leaderEmail
	if formSubmitted then ' get form fields
		singleEmail = checkNull(Request.Form("singleEmail"),50)
		singleEmailSubject = checkNull(Request.Form("singleEmailSubject"),"memo")
		singleEmailBody = checkNull(Request.Form("singleEmailBody"),"memo")
		if isNull(singleEmailSubject) or singleEmailSubject = "" then singleEmailSubject = defaultSingleEmailSubject
		
		emailReport = checkNull(Request.Form("emailReport"),"t/f") ' functions_formatting
	end if ' emailReport
	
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
	if not emailReport then groupInfo = groupInfo & "<br>Username and password: " & userName & " / " & password
	if not emailReport then groupInfo = groupInfo & "<br><b>Notes:</b> " & notes 
'	groupInfo = groupInfo & "</td></tr>" & chr(10)
	if extraLogInfo <> "" then groupInfo = groupInfo & "<br>" & extraLogInfo
'	groupInfo = groupInfo & "<tr><td colspan='" & colSpan & "'>" & chr(10)
	if activeAsiHtml <> "" then groupInfo = groupInfo & "<br>" & activeAsiHtml
	if activeOasiHtml <> "" then groupInfo = groupInfo & "<br>" & activeOasiHtml
	if activeAssetHtml <> "" then groupInfo = groupInfo & "<br>" & activeAssetHtml
	if resultsAccessHtml <> "" then groupInfo = groupInfo & "<br>" & resultsAccessHtml
	groupInfo = groupInfo & "</td></tr>" & chr(10)

'	+++++	Date entered / Original ID# column heading check
	col3Label = "Date<br>entered"
	SQL = "SELECT lblDate FROM contact WHERE ((contact.groupCode)=" & groupCode & ") AND (lblVersion = '13R')"
	rsDB.Open SQL, instConn, 1,3
	if not rsDB.EOF and not rsDB.BOF then ' no asi's (13R) found
		lblDate = rsDB("lblDate")
		if isNull(lblDate) or lblDate = "" then
			col3Label = "Original<br>ID#"
	'		orderBy = " ORDER BY originalID"
		end if
	end if
	rsDB.close
	
	editGroupHtml = "<a href='log_edit.asp?gc=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_log_edit.gif' width='18' height='18' border='0'>&nbsp;Edit the Group " & groupCode & " Log Entry</a>"
	
	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_log.gif' width='18' height='18' border='0'>"
'	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"

'	pageInfoNewHtml = "<a href='log_edit.asp?ID=0' class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_log_new.gif' width='18' height='18' border='0'>&nbsp;Add a new " & pageSingle & "</a>"
'	pageInfoNewHtml = "<a href='" & frameName & "_edit.asp?ID=0'><img src='" & getServerImageUrl() & "images/system/icon_system_" & frameName & "_new.gif' width='18' height='18' border='0'></a>&nbsp;<a href='" & frameName & "_edit.asp?ID=0' class='linkMed'>Add a new " & pageSingle & "</a>"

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

<map name="styles">
	<area shape="rect" coords="0,0,21,65" href="javascript:sortColumn('intrinsic');">
	<area shape="rect" coords="22,0,43,65" href="javascript:sortColumn('competitive');">
	<area shape="rect" coords="44,0,65,65" href="javascript:sortColumn('power');">
	<area shape="rect" coords="66,0,87,65" href="javascript:sortColumn('personal');">
	<area shape="rect" coords="88,0,109,65" href="javascript:sortColumn('social');">
	<area shape="rect" coords="110,0,131,65" href="javascript:sortColumn('entrusting');">
	<area shape="rect" coords="132,0,153,65" href="javascript:sortColumn('collaborative');">
	<area shape="rect" coords="154,0,175,65" href="javascript:sortColumn('contributory');">
	<area shape="rect" coords="176,0,198,65" href="javascript:sortColumn('vicarious');">
</map>

<!--#include virtual='/ssi/banner_admin.asp'-->

<!--  <tr class='heading1'>
	<td width='<%=tableWidth-100%>' colspan='<%=colSpan-1%>'><img src='../images/spacer.gif' width='<%=tableWidth-100%>' height='1'></td>
	<td width='100'><img src='../images/spacer.gif' width='20' height='1'></td>
  </tr>
  -->

<%
'	+++++	Set up html block html
'	Add basePageTitle, pageTitle and pageIconHtml
	reportPageTitle = extraCssHtml
	reportPageTitle = reportPageTitle & "<tr class='heading1'>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td class='tableStyle2aDiv' height='26' colspan='" & emailColSpan-1 & "'>" & basePageTitle & pageTitle & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td class='tableStyle2aDiv' align='right'>" & pageIconHtml & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "</tr>" & chr(10)
	reportPageTitle = getBlockHtmlOpenTable(emailTableWidth,"tableStyle2a") & reportPageTitle & getBlockHtmlCloseTable()' & "&nbsp;"

'	+++++	Display page heading
	Response.Write(reportPageTitle)
	
	autoEmailSubject = defaultSingleEmailSubject ' "ASI group " & groupCode & " activity status"' & application("domainName")
	completeReportPage = "" ' reset.  Will contain all report data in html form
	block1Data = "" ' ASI records
'	block2Data = "" ' Data capture forms used
'	block3Data = "" ' Not used
%>
<div align='center'><center>
<table class='fontMed' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr>
    <td width="<%=tableWidth%>"><img src='../images/spacer.gif' width="<%=tableWidth%>" height="1"></td><!--  -->
  </tr>
<%
'	+++++++++++++++++++++++++++++
	if emailReport then ' create email report status message
		if not isNull(parseEmail(singleEmail)) then	' valid email address ' ssi/functions_formatting		
			msgCode = 2 ' report to be emailed
			else
				msgCode = 1 ' not valid email address
		end if
	end if

'	+++++	Prepare status messages
	select case msgCode
		case "1"
			msgText = "Please enter a valid email address to send this report to.<br>&nbsp;"
		case "2"
			msgText = "The report has been emailed <font color='#009900'>successfully</font>.<br>&nbsp;"
		case else
			msgText = ""
	end select

'	+++++	Display message text if needed
'	if msgText <> "" then call displayMsg(msgText) ' functions_extras

'	+++++	Display assembled group info	
	Response.Write( groupInfo )
%>
  <tr>
    <td colspan='<%=colSpan%>'><%=editGroupHtml%></td>
  </tr>
</table>
</center></div>

<form method='post' action='inventory_remove.asp?task=remove' id='deleteForm' name='deleteForm'>

<%
	emailList = ""
	totalRecordCount = 0
	
	htmlTableSpacers =					  "<tr>" & chr(10)
	htmlTableSpacers = htmlTableSpacers & "	<!--extraColumn-->"
	htmlTableSpacers = htmlTableSpacers & "	<td width='40'><img src='../images/spacer.gif' height='2' width='40'></td>" & chr(10)' ID
	htmlTableSpacers = htmlTableSpacers & "	<td width='60'><img src='../images/spacer.gif' height='2' width='60'></td>" & chr(10)' date
	htmlTableSpacers = htmlTableSpacers & "	<td width='30'><img src='../images/spacer.gif' height='2' width='30'></td>" & chr(10)' sex / age
	htmlTableSpacers = htmlTableSpacers & "	<td width='30'><img src='../images/spacer.gif' height='2' width='30'></td>" & chr(10)' education
	htmlTableSpacers = htmlTableSpacers & "	<td width='180'><img src='../images/spacer.gif' height='2' width='180'></td>" & chr(10)' name
	htmlTableSpacers = htmlTableSpacers & "	<td width='26'><img src='../images/spacer.gif' height='2' width='26'></td>" & chr(10)' CM
	for c = 1 to 9 ' 9 scores 22 * 9 = 198px
		htmlTableSpacers = htmlTableSpacers & "	<td width='22'><img src='../images/spacer.gif' height='2' width='22'></td>" & chr(10)
	next
	htmlTableSpacers = htmlTableSpacers & "	<td width='16'><img src='../images/spacer.gif' height='2' width='16'></td>" & chr(10)' graph
	htmlTableSpacers = htmlTableSpacers & "	<td width='20'><img src='../images/spacer.gif' height='2' width='20'></td>" & chr(10)' print
	htmlTableSpacers = htmlTableSpacers & "	<td width='20'><img src='../images/spacer.gif' height='2' width='20'></td>" & chr(10)' delete box
	htmlTableSpacers = htmlTableSpacers & "</tr>" & chr(10)

'	Two table spacings needed, one with the extra colored column	
	htmlTableSpacers1 = replace(htmlTableSpacers,"<!--extraColumn-->","")
	htmlTableSpacers2 = replace(htmlTableSpacers,"<!--extraColumn-->","<td width='20'><img src='../images/spacer.gif' height='2' width='20'></td>")
	
'	Set up table spacing
	Response.Write("<div align='center'><center>" & chr(10))' main table layout
	Response.Write("<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
	Response.Write(htmlTableSpacers2)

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
	
	function displayRecordData(subTableWidth,subColSpan,subTotalRecordCount)
		rCount = 0
		mCount = 0
		fCount = 0
		uCount = 0

		if not rsDB.EOF and not rsDB.BOF then ' records found
		
			if subTotalRecordCount = 0 then call displayHeadings()
					
		'	lblDate = rsDB("lblDate")
			col3Label = "Date<br>submitted"
		'	if isNull(lblDate) or lblDate = "" or lblDate = " " then col3Label = "Original<br>ID#"
			lblVersion = rsDB("lblVersion") ' 13R (ASI), 13O (OASI), 13A ASSET, 13F,13M,13G, 13FO, 13MO, 13GO, 13C db comp.
			
			inventoryColor = "#9999cc"
			lblText = "ASI"
			if lblVersion = "13O" then inventoryColor = "#99ff99"
			if lblVersion = "13O" then lblText = "OASI"
			if lblVersion = "13A" then inventoryColor = "#ffcc99"
			if lblVersion = "13A" then lblText = "ASSET"
			if lblVersion = "13C" then inventoryColor = "#999999"
			if lblVersion = "13C" then lblText = "Composite"
			
			Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & subTableWidth & "' height='2'></td></tr>" & chr(10))
			Response.Write("<tr><td valign='middle' width='20' bgcolor='" & inventoryColor & "'><a href='inventory.asp?search=yes&searchFilter=" & lblVersion & "&searchField=groupCode&searchText=" & groupCode & "'><img src='images/text_" & lblText & ".gif' border='0'></a></td>" & chr(10))' label
			Response.Write("<td colspan='" & colSpan & "' width='" & subTableWidth-20 & "'>" & chr(10))' cell contains the records / composites table
			Response.Write("<div align='center'><center>" & chr(10))
			Response.Write("<table class='tableFont' border='0' cellpadding='0' cellspacing='0' width='" & subTableWidth-20 & "'>" & chr(10))
			Response.Write(htmlTableSpacers1)
		
			rowFormat = "tableFont"
			while not rsDB.EOF ' display records
				emailLink = "&nbsp;"
				if lblVersion = "13C" then 
					ID = rsDB("compositeID")
					lblDate = setDate(rsDB("dateAdded"))
					fullName = rsDB("title")
					
					else
						ID = rsDB("ID")
						lblDate = setDate(rsDB("lblDate"))
						firstName = rsDB("firstName")
						lastName = rsDB("lastName")
						if isNull(firstName) and isNull(lastName) then firstName = "No name on file"
						fullName = firstName & "&nbsp;" & lastName
						if sortBy = "lastName" then fullName = lastName & ", " & firstName
						
						email = rsDB("email")
						if email <> "" and not isNull(email) and email <> " " then
							emailLink = "<a href='mailto:" & email & "?subject=The Achieving Styles inventory" & "'><img src='../images/system/icon_envelope.gif' border='0' alt='Email " & firstName & " " & lastName & "'></a>"
							emailList = emailList & email & ","
						end if
				end if
				
				col3Text = lblDate
				if len(fullName) > 38 then fullName = left(fullName,37) & ".."
				if not(rsDB("activeRecord")) then fullName = "<strike>" & fullName & "</strike>"
				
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
				recDisplay = "inventory_display.asp?ID=" & ID
				printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & lastName & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
'				printLink = "<a href='../instruments/results.asp?view=true&ID=" & ID & "&lastName=" & lastName & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
				graphLink = "<a href='graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'></a>"
				
				delLink = "<input type='hidden' name='box" & ID & "' value='false'><a href='javascript:addDel(" & ID & ")' onMouseOver='delHov(" & ID & ")' onMouseOut='delOut(" & ID & ")'><img src='../images/system/icon_delete.gif' name='del" & ID & "' width='20' height='20' border='0' alt='Select this record to be deleted'></a>"
				
				lblType = ""
				select case lblVersion ' update any links or images
					case "13A"
						fullName = rsDB("assetTitle")
						fullName = "<font color='#663300'>" & fullName & "</font>"
						recDisplay = "asset_edit.asp?ID=" & ID
						printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & lastName & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						graphLink = "<a href='graph_setup.asp?ID=" & ID & "A'><img src='../images/system/icon_system_asset.gif' width='18' height='18' border='0'></a>"
						delLink = "<input type='hidden' name='box" & ID & "999999' value='false'><a href='javascript:addDel(" & ID & "999999)' onMouseOver='delHov(" & ID & "999999)' onMouseOut='delOut(" & ID & "999999)'><img src='../images/system/icon_delete.gif' name='del" & ID & "999999' width='20' height='20' border='0' alt='Select this record to be deleted'></a>"
						lblType = "A"
					
					case "13C"
					'	fullName = rsDB("assetTitle")
					'	fullName = "<font color='#663300'>" & fullName & "</font>"
						recDisplay = "composites_db_edit.asp?compositeID=" & ID
						printLink = ""'<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & lastName & "'><img src='../images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						graphLink = "<a href='graph_setup.asp?ID=" & ID & "C'><img src='../images/system/icon_system_composites_group.gif' width='18' height='18' border='0'></a>"
						delLink = ""
						lblType = "C"
					
					case "13O"
						graphLink = "<a href='graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_system_oasi.gif' width='18' height='18' border='0'></a>"
		
					case "13G","13F","13M","13GO","13FO","13MO"
						fullName = "<font color='#666666'>" & fullName & "</font>"
						graphLink = "<a href='graph_setup.asp?ID=" & ID & "C'><img src='../images/system/icon_system_composites_group.gif' width='18' height='18' border='0'></a>"
						lblType = "C"
				end select
			
				if not session("deleteActive") then delLink = "&nbsp;"
				if not rsDB("activeRecord") then delLink = "&nbsp;"
				
				
				Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
				Response.Write("<td><a href='" & recDisplay & "' class='tableLink'>" & ID & lblType & "</a>&nbsp;</td>" & chr(10))' ID
				Response.Write("<td>" & col3Text & "&nbsp;</td>" & chr(10))' date
				Response.Write("<td>" & theSex & theAge & "</td>" & chr(10))' sex / age
				Response.Write("<td>" & comEdu & "&nbsp;&nbsp;</td>" & chr(10))' education
				Response.Write("<td>&nbsp;<a href='" & recDisplay & "' class='tableLink'>" & fullName & "</a></td>" & chr(10))' name
				Response.Write("<td>" & showOnePlace(rsDB("cMean")) & "</td>" & chr(10))' CM
				for count = 1 to 9
					Response.Write("<td>" & showOnePlace(rsDB("style" & count)) & "</td>" & chr(10))' Styles
				next
				Response.Write("<td align='center'>" & graphLink & "</td>" & chr(10))' graph
				Response.Write("<td align='center'>" & printLink & "</td>" & chr(10))' print
				Response.Write("<td>" & delLink & "</td>" & chr(10))	' delete
				Response.Write("</tr>" & chr(10))
				
'				+++++  Add info for emailed report
				recordData = recordData & "<tr class='" & rowFormat & "'>" & chr(10)
			'	recordData = recordData & "<td width='80'>" & ID & lblType & "</a>&nbsp;</td>" & chr(10)' ID
				recordData = recordData & "<td width='80'>" & col3Text & "&nbsp;</td>" & chr(10)' date
				recordData = recordData & "<td width='30'>" & theSex & theAge & "</td>" & chr(10)' sex / age
			'	recordData = recordData & "<td>" & comEdu & "&nbsp;&nbsp;</td>" & chr(10)' education
				recordData = recordData & "<td colspan='" & emailColSpan-3 & "'>&nbsp;" & fullName & "</td>" & chr(10)' name
				recordData = recordData & "<td></td>" & chr(10)
				recordData = recordData & "</tr>" & chr(10)
				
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
				Response.Write("<tr><td></td><td></td><td colspan='" & colSpan - 2 & "'><font color='#663300'>" & formatS(rCount,lblText & " inventory is",lblText & " inventories are") & " in this group. (" & formatS(fCount,"female","females") & ", " & formatS(mCount,"male","males") & ", " & formatS(uCount,"undef.","undefs.") & ")</td></tr>" & chr(10))
			end if
		
		end if
	
		displayRecordData = rCount
	end function
	

'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  ASI info +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
	fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13R' AND activeRecord=true"
	
	recordData = "" ' reset and then created by displayRecordData()
	SQL = selectSQL & fromSQL & whereSQL & orderBy
	rsDB.Open SQL, instConn, 0,1
	asiCount = displayRecordData(tableWidth,colSpan,totalRecordCount) ' display and count asi records
	rsDB.Close
	
	dataBlockHeading = getBlockCrLfHtml(emailColSpan)
	dataBlockHeading = dataBlockHeading & "<tr class='heading1'>" & chr(10)
	dataBlockHeading = dataBlockHeading & "  <td class='tableStyle2aDiv' height='26' colspan='" & emailColSpan-1 & "'>Individual Inventory Records (" & asiCount & ")</td>" & chr(10)
	dataBlockHeading = dataBlockHeading & "  <td class='tableStyle2aDiv' align='right'><img src='" & getServerImageUrl() & "images/system/icon_system_asi.gif' width='18' height='18' border='0'></td>" & chr(10)
	dataBlockHeading = dataBlockHeading & "</tr>" & chr(10)
	block1Data = dataBlockHeading & recordData & getBlockDivHtml(emailTableWidth,emailColSpan)
	
	if asiCount > 0 then
'		++++++++++++++++++++++++++++++++++++++++++
'		++++++++++++++  ASI Composite info +++++++
		totalRecordCount = totalRecordCount + asiCount
		
		SQL = "SELECT composites.*, stanDev.* FROM composites INNER JOIN stanDev ON composites.compositeID = stanDev.compositeID WHERE (composites.groupCode=" & groupCode & ") AND (composites.lblVersion='13G' OR composites.lblVersion='13F' OR composites.lblVersion='13M')"
		rsDB.Open SQL, comConn, 0,1 ' get all asi composites for this group number
		if not rsDB.BOF and not rsDB.EOF then ' composites found
			Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10))
			rowFormat = "tableFont"
			While Not rsDB.EOF ' display asi composites
				lblVersion = rsDB("lblVersion")
				title = rsDB("title")
				
				compositeID = rsDB("composites.compositeID")
				comDisplay = "graph_setup.asp?ID=" & compositeID & "C"
				
				graphLink = "<a href='graph_setup.asp?ID=" & compositeID & "C'><img src='../images/system/icon_system_composites_group.gif' width='18' height='18' border='0'></a>"
	
				Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
				Response.Write("<td><a href='" & comDisplay & "' class='tableLink'>" & compositeID & "C</a>&nbsp;</td>" & chr(10))' ID
				Response.Write("<td>" & setDate(rsDB("dateUpdated")) & "&nbsp;</td>" & chr(10))' date
				Response.Write("<td>" & showOnePlace(cdbl(rsDB("avgAge"))) & "</td>" & chr(10))' age
				Response.Write("<td>" & showOnePlace(cdbl(rsDB("avgEdu"))) & "&nbsp;</td>" & chr(10))' education
				Response.Write("<td>&nbsp;<a href='" & comDisplay & "' class='tableLink'>" & title & "</a></td>" & chr(10))' title - name
				Response.Write("<td>" & showOnePlace(rsDB("cMean")) & "</td>" & chr(10))' CM
				for count = 1 to 9
					Response.Write("<td>" & showOnePlace(rsDB("style" & count )) & "</td>" & chr(10))' Styles
				next
				Response.Write("<td align='center'>" & graphLink & "</td>" & chr(10))' graph
				Response.Write("<td>&nbsp;</td><td>&nbsp;</td></tr>" & chr(10))' print / delete

				if rowFormat = "tableFont" then
					rowFormat = "tableFont2"
					else
						rowFormat = "tableFont"
				end if
					
'				++++++ standard dev set
				sdPercent = round(( rsDB("comCount") / asiCount ) * 100,0)
					
				Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
				Response.Write("<td>&nbsp;</td>" & chr(10))' ID
				Response.Write("<td>&nbsp;</td>" & chr(10))' date
				Response.Write("<td><font color='#996600'>" & showOnePlace(cdbl(rsDB("sdAge"))) & "</td>" & chr(10))' age
				Response.Write("<td><font color='#996600'>" & showOnePlace(cdbl(rsDB("sdEdu"))) & "&nbsp;</td>" & chr(10))' education
				Response.Write("<td>&nbsp;<font color='#996600'>" & sdPercent & "% SD</td>" & chr(10))' name
				Response.Write("<td><font color='#996600'>" & showOnePlace(rsDB("sdcMean")) & "</td>" & chr(10))' CM
				for count = 1 to 9
					Response.Write("<td><font color='#996600'>" & showOnePlace(rsDB("sdStyle" & count )) & "</td>" & chr(10))' Styles
				next
				Response.Write("<td align='center'>&nbsp;</td>" & chr(10))' graph
				Response.Write("<td>&nbsp;</td><td>&nbsp;</td></tr>" & chr(10))' print / delete

				if rowFormat = "tableFont" then
					rowFormat = "tableFont2"
					else
						rowFormat = "tableFont"
				end if
								
				rsDB.MoveNext
			Wend
			
		end if
		rsDB.close
	
		Response.Write("</table></center></div></td></tr>" & chr(10))' asi chart table
		Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10))
	
	end if ' asiCount > 0
	
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  OASI info ++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
	fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13O' AND activeRecord=true"

	recordData = "" ' reset and then created by displayRecordData()
	SQL = selectSQL & fromSQL & whereSQL & orderBy
	rsDB.Open SQL, instConn, 0,1
	oasiCount = displayRecordData(tableWidth,colSpan,totalRecordCount) ' display and count oasi records
	rsDB.Close
	
	dataBlockHeading = getBlockCrLfHtml(emailColSpan)
	dataBlockHeading = dataBlockHeading & "<tr class='heading1'>" & chr(10)
	dataBlockHeading = dataBlockHeading & "  <td class='tableStyle2aDiv' height='26' colspan='" & emailColSpan-1 & "'>Organizational Inventory Records (" & oasiCount & ")</td>" & chr(10)
	dataBlockHeading = dataBlockHeading & "  <td class='tableStyle2aDiv' align='right'><img src='" & getServerImageUrl() & "images/system/icon_system_oasi.gif' width='18' height='18' border='0'></td>" & chr(10)
	dataBlockHeading = dataBlockHeading & "</tr>" & chr(10)
	block2Data = dataBlockHeading & recordData & getBlockDivHtml(emailTableWidth,emailColSpan)
	
	if oasiCount > 0 then
'		++++++++++++++++++++++++++++++++++++++++++
'		+++++++++++++  OASI Composite info +++++++
		totalRecordCount = totalRecordCount + oasiCount
		
		SQL = "SELECT composites.*, stanDev.* FROM composites INNER JOIN stanDev ON composites.compositeID = stanDev.compositeID WHERE (composites.groupCode=" & groupCode & ") AND (composites.lblVersion='13GO' Or composites.lblVersion='13FO' Or composites.lblVersion='13MO')"
		rsDB.Open SQL, comConn, 0,1 ' get all composites for this group number
		if not rsDB.BOF And not rsDB.EOF then '  composites found
			Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10))
			rowFormat = "tableFont"
			While Not rsDB.EOF ' display oasi composites
				title = rsDB("title")
				
				compositeID = rsDB("composites.compositeID")
				comDisplay = "graph_setup.asp?ID=" & compositeID & "C"
					
				if not isNull(lastName) then lastName = replace(lastName," ","_")
				graphLink = "<a href='graph_setup.asp?ID=" & compositeID & "C'><img src='../images/system/icon_system_composites_group.gif' width='18' height='18' border='0'></a>"
	
				Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
				Response.Write("<td><a href='" & comDisplay & "' class='tableLink'>" & compositeID & "C</a>&nbsp;</td>" & chr(10))' ID
				Response.Write("<td>" & setDate(rsDB("dateUpdated")) & "&nbsp;</td>" & chr(10))' date
				Response.Write("<td>" & showOnePlace(cdbl(rsDB("avgAge"))) & "</td>" & chr(10))' age
				Response.Write("<td>" & showOnePlace(cdbl(rsDB("avgEdu"))) & "&nbsp;</td>" & chr(10))' education
				Response.Write("<td>&nbsp;<a href='" & comDisplay & "' class='tableLink'>" & title & "</a></td>" & chr(10))' title - name
				Response.Write("<td>" & showOnePlace(rsDB("cMean")) & "</td>" & chr(10))' CM
				for count = 1 to 9
					Response.Write("<td>" & showOnePlace(rsDB("style" & count )) & "</td>" & chr(10))' Styles
				next
				Response.Write("<td align='center'>" & graphLink & "</td>" & chr(10))' graph
				Response.Write("<td>&nbsp;</td><td>&nbsp;</td></tr>" & chr(10))' print / delete
					
				if rowFormat = "tableFont" then
					rowFormat = "tableFont2"
					else
						rowFormat = "tableFont"
				end if
					
'				++++++ standard dev set
				sdPercent = round(( rsDB("comCount") / oasiCount ) * 100,0)
					
				Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
				Response.Write("<td>&nbsp;</td>" & chr(10))' ID
				Response.Write("<td>&nbsp;</td>" & chr(10))' date
				Response.Write("<td><font color='#996600'>" & showOnePlace(cdbl(rsDB("sdAge"))) & "</td>" & chr(10))' age
				Response.Write("<td><font color='#996600'>" & showOnePlace(cdbl(rsDB("sdEdu"))) & "&nbsp;</td>" & chr(10))' education
				Response.Write("<td>&nbsp;<font color='#996600'>" & sdPercent & "% SD</td>" & chr(10))' name
				Response.Write("<td><font color='#996600'>" & showOnePlace(rsDB("sdcMean")) & "</td>" & chr(10))' CM
				for count = 1 to 9
					Response.Write("<td><font color='#996600'>" & showOnePlace(rsDB("sdStyle" & count )) & "</td>" & chr(10))' Styles
				next
				Response.Write("<td align='center'>&nbsp;</td>" & chr(10))' graph
				Response.Write("<td>&nbsp;</td><td>&nbsp;</td></tr>" & chr(10))' print / delete

				if rowFormat = "tableFont" then
					rowFormat = "tableFont2"
					else
						rowFormat = "tableFont"
				end if
					
				rsDB.MoveNext
			Wend
				
		end if
		rsDB.close
		
		Response.Write("</table></center></div></td></tr>" & chr(10))' oasi chart table
		Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10))
			
	end if ' oasiCount > 0
	
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  Asset info +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
	fromSQL = "FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13A' AND activeRecord=true"
	
	recordData = "" ' reset and then created by displayRecordData()
	SQL = selectSQL & fromSQL & whereSQL' & orderBy
	rsDB.Open SQL, assetConn, 0,1
	assetCount = displayRecordData(tableWidth,colSpan,totalRecordCount) ' display and count records
	rsDB.Close
	
	dataBlockHeading = getBlockCrLfHtml(emailColSpan)
	dataBlockHeading = dataBlockHeading & "<tr class='heading1'>" & chr(10)
	dataBlockHeading = dataBlockHeading & "  <td class='tableStyle2aDiv' height='26' colspan='" & emailColSpan-1 & "'>ASSET Records (" & assetCount & ")</td>" & chr(10)
	dataBlockHeading = dataBlockHeading & "  <td class='tableStyle2aDiv' align='right'><img src='" & getServerImageUrl() & "images/system/icon_system_asset.gif' width='18' height='18' border='0'></td>" & chr(10)
	dataBlockHeading = dataBlockHeading & "</tr>" & chr(10)
	block3Data = dataBlockHeading & recordData & getBlockDivHtml(emailTableWidth,emailColSpan)
	
	if assetCount > 0 then
		totalRecordCount = totalRecordCount + assetCount
		
		Response.Write("</table></center></div></td></tr>" & chr(10))' chart table
		Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10))
	end if
	

'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  database composites info +++++++++++++++++
	selectSQL = "SELECT composites.lblVersion, composites.activeRecord, composites.compositeID, composites.title, composites.dateAdded, composites.style1, composites.style2, composites.style3, composites.style4, composites.style5, composites.style6, composites.style7, composites.style8, composites.style9, composites.cMean "
	fromSQL = "FROM composites "
	whereSQL = "WHERE composites.groupCode=" & groupCode & " AND lblVersion = '13C' AND activeRecord=true"
	
	SQL = selectSQL & fromSQL & whereSQL' & orderBy
	rsDB.Open SQL, comConn, 0,1
	comCount = displayRecordData(tableWidth,colSpan,totalRecordCount) ' display and count records
	rsDB.Close
	
	if comCount > 0 then
		totalRecordCount = totalRecordCount + comCount
		
		Response.Write("</table></center></div></td></tr>" & chr(10))
		Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10))
	end if
	
'	delete selected icon	
	Response.Write("<tr><td colspan='" & colSpan + 1 & "' align='right'><a href='javascript:deleteSelected();' onMouseOver='sendHov();' onMouseOut='sendOut();'><img src='../images/spacer.gif' name='delSelected' width='100' height='22' border='0'></a></td></tr>" & chr(10))
	Response.Write("</table></center></div>" & chr(10))' main table

'	Set up footer links
'	++++++++++++++++++++++++++++++++++++++++++

'	has an asset comparison has been run
	if isNull(prevCompGroupCode) or prevCompGroupCode = "" then
		' nothing
		else
			select case prevCompLblVer
				case "13R"
					lblText = "ASI's"
				case "13O"
					lblText = "OASI's"
			end select
			assetCompLink = "Group " & prevCompGroupCode & " " & lblText & " have been ranked against ASSET ID# " & prevCompAssetID & ".  <img src='../images/nav_dot.gif'>&nbsp;<a href='asset_comparison.asp?ID=" & prevCompAssetID & "&compGroupCode=" & prevCompGroupCode & "' class='linkMed'>View the ranking</a><br>&nbsp;<br>"
	end if
	
'	email list
	if len(emailList) <> 0 then emailList = left(emailList,(len(emailList)-1))
	
	Response.Write("<div align='center'><center>" & chr(10))
	Response.Write("<table class='tableFont' border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
			
	if totalRecordCount > 0 then '	show email group and create composite set links
%>
	  <tr>
		<td align="center"><%=assetCompLink%><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="mailto:<%=emailList%>?subject=The Achieving Styles Inventory" class="linkMed">Email the group</a>&nbsp;<img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18"><img src='../images/spacer.gif' WIDTH="60" HEIGHT="1"><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="composites_group_build.asp?groupCode=<%=groupCode%>" class="linkMed">Create the Group Composite Set</a>&nbsp;<img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">
		<br>&nbsp;<br><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="composites_db_edit.asp?compositeID=0&groupCode=<%=groupCode%>" class="linkMed">Create a new Sub-Group Composite</a>&nbsp;<img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">
		<br>&nbsp;<br><%=editGroupHtml%><br>&nbsp;</td>
	  </tr>
	</form><!-- deleteForm -->
<%
'		+++++++++++++++++++++++++++++++++++++++
'		+++++	Create report options form html for admin page
		reportFormOpenHtml =					  "<form method='post' action='" & frameName & ".asp?groupCode=" & groupCode & "' name='reportForm' id='reportForm'>" & chr(10)
		reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='formSubmitted' value='true'>" & chr(10)
		reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='emailReport' value='false'>" & chr(10)
		
		reportFormCloseHtml = "</form>" & chr(10)

	'	+++++	Create email report to an address form html for admin page
		emailFormHtml = makeEmailFormHtml(ID,frameName,emailColSpan,singleEmail,singleEmailSubject,singleEmailBody) ' functions_formatting

'		+++++++++++++++++++++++++++++
'		+++++	Display email report options
		Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & newDateFormHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())
		msgCode = 0
		if emailReport then ' email report to a single email address
'			+++++	Create html for emailed report
			completeReportPage = getBlockHtmlOpenTable(emailTableWidth,"fontMed") & groupInfo & getBlockHtmlCloseTable()
			completeReportPage = completeReportPage & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & block1Data & getBlockHtmlCloseTable()
			completeReportPage = completeReportPage & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & block2Data & getBlockHtmlCloseTable()
			completeReportPage = completeReportPage & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & block3Data & getBlockHtmlCloseTable()
			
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
				call sendEmail(application("mainEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting

				else
					msgCode = 1 ' not valid email address
			end if
		end if

'		+++++	Display message text if needed
		if msgText <> "" then
			Response.Write(getBlockHtmlOpenTable(tableWidth,"fontMed"))
			call displayMsg(msgText)
			Response.Write(getBlockHtmlCloseTable())
		end if
	
'		+++++	Display emailed report
		Response.Write(htmlEmailMessage)
	
		else
			Response.Write(getBlockHtmlOpenTable(tableWidth,"fontMed"))
			Response.Write("<tr><td align='center'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><font color='#663300'>There are no records for this group on file.</font><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
			Response.Write("<tr><td align='center'><img src='../images/spacer.gif' width='1' height='600'></td></tr>" & chr(10))
			Response.Write(getBlockHtmlCloseTable())
	end if
	
	Set rsDB = Nothing
%>


<form method='post' action='<%=frameName%>.asp?search=yes&groupCode=<%=groupCode%>' id='searchForm' name='searchForm'>
  <input type='hidden' name='sortBy' value='<%=sortBy%>'>
  <input type='hidden' name='lowHigh' value='<%=lowHigh%>'>
</form>
  
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
