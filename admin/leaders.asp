<%
'	Phase 8.0 10/12/2005 : rev1 3/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("adminAccess") then Response.Redirect("recent.asp")
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
'	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "group leader"
	pageMultiple = "certified associate's"
	rCountText = "<!-!> on file."'	<!-!> is replaced on display
	frameName = "leaders"
	tableWidth = 720
	colSpan = 9
	
	pageTitle = "Group Leader Management"

'	+++++	Define Group Leader Row vars
	dim glRow, glRowLen, sortName, glRowArray(9999,3)
	dim glRowOutput, logCount, rTotAssess, glRowPageLen
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	set rsDB2 = Server.CreateObject("ADODB.Recordset")
	set rsDBTot = Server.CreateObject("ADODB.Recordset")
'	+++++	Set up record count text
	if lcase(session("leaderYear")) <> "all" then
	'	yearFilter = " AND (dateAdded >= #1/1/" & session("leaderYear") & "# AND dateAdded <= #12/31/" & session("leaderYear") & "#)"
		yearFilter = " AND (dateUpdated >= '" & session("leaderYear") & "-01-01' AND dateUpdated <= '" & session("leaderYear") & "-12-31')"
		yearFilterText = " from the year " & session("leaderYear")
		else
			yearFilterText = " from all years"
	end if
'	+++++	Determine search state
	select case Request.QueryString("search")
		case "yes"
			Session("searchField") = Request.Form("searchField") ' look for form field first
			Session("searchText") = Request.Form("searchText") ' look for form field first
			if Request.QueryString("searchField") <> "" then Session("searchField") = Request.QueryString("searchField") ' ver 2.0 5/1/2005
			if Request.QueryString("searchText") <> "" then Session("searchText") = Request.QueryString("searchText")
		case "hold"
			Session("searchField") = Session("searchField")
			Session("searchText") = Session("searchText")
		case else
			Session("searchField") = ""
			Session("searchText") = ""
	end select
	
	session("searchText") = trim(replace(Session("searchText"),chr(34),"")) ' remove " from SQL statement

	if Session("searchText") <> "" and isNumeric(Session("searchText")) and Session("searchField") <> "year" then Session("searchField") = "accountID"

'	+++++	Set up search criteria for SQL SELECT statement
	select case Session("searchField")
		case "accountID"
		'	SQLsearch = " WHERE account.ID LIKE ""%" & Session("searchText") & "%"" AND activeRecord=true"
			SQLsearch = " WHERE account.ID=" & Session("searchText")'& " AND activeRecord=true"
			rCountText = "<!-!> with '" & Session("searchText") & "' as an account ID number on file."
			accountIDSearch = " selected"
			
		case "fullName"
			if inStr(Session("searchText")," ") > 1 then
				firstName = left(Session("searchText"),inStr(Session("searchText")," ")-1)
				lastName = mid(Session("searchText"),inStr(Session("searchText")," ")+1)
				SQLsearch = " WHERE (firstName LIKE '%" & firstName & "%' AND lastName LIKE '%" & lastName & "%')"' AND activeRecord=true"
				else
					SQLsearch = " WHERE (firstName LIKE '%" & Session("searchText") & "%' OR lastName LIKE '%" & Session("searchText") & "%' OR account.ID LIKE '%" & Session("searchText") & "%')"' AND activeRecord=true"
			end if
			rCountText = "<!-!> with '" & Session("searchText") & "' in the name on file."
			fullNameSearch = " selected"
			sortBy = "lastName"
			
		case "email"
			SQLsearch = " WHERE email LIKE ""%" & Session("searchText") & "%"""
			rCountText = "<!-!> with '" & Session("searchText") & "' in the email address on file."
			emailSearch = " selected"
			sortBy = "firstName"
			
		case "companyName"
			SQLsearch = " WHERE companyName LIKE ""%" & Session("searchText") & "%"""
			rCountText = "<!-!> with '" & Session("searchText") & "' in the company name on file."
			companyNameSearch = " selected"
			sortBy = "companyName"
			
		case "city"
			SQLsearch = " WHERE billCity LIKE ""%" & Session("searchText") & "%"""' AND activeRecord=true"
			rCountText = "<!-!> in the city of '" & Session("searchText") & "' on file."
			citySearch = " selected"
			sortBy = "city"
			
		case "state"
			SQLsearch = " WHERE billState LIKE ""%" & Session("searchText") & "%"""' AND activeRecord=true"
			rCountText = "<!-!> in the state of '" & Session("searchText") & "' on file."
			stateSearch = " selected"
			sortBy = "state"
			
		case "phoneNum"
			SQLsearch = " WHERE phoneNum LIKE ""%" & Session("searchText") & "%"""' AND activeRecord=true"
			rCountText = "<!-!> with '" & Session("searchText") & "' in the phone number on file."
			phoneNumSearch = " selected"
			
		case "dateAdded"
			if isDate(Session("searchText")) then
				SQLsearch = " WHERE dateAdded='" & formatDate(Session("searchText")) & "'"' AND activeRecord=true"
				rCountText = "<!-!> added '" & Session("searchText") & "' on file."
				else
					SQLsearch = " WHERE account.ID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Please enter a proper date in the format month/day/year."
			end if	
			dateAddedSearch = " selected"
			
		case "year"
			if isNumeric(Session("searchText")) then
				startDate = dateSerial(Session("searchText"),1,1)
				endDate = dateSerial(Session("searchText"),12,31)
				SQLsearch = " WHERE ( dateAdded BETWEEN '" & formatDate(startDate) & "' AND '" & formatDate(endDate) & "')"' AND activeRecord=true"
				rCountText = "<!-!> added in the year " & Session("searchText") & " on file."
				else
					SQLsearch = " WHERE account.ID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Enter a numeric year."
			end if	
			yearSearch = " selected"
			
		case "monthYear"
			if instr(Session("searchText"),"/") > 0 then
				theMonth = left(Session("searchText"),inStr(Session("searchText"),"/")-1)
				theYear = mid(Session("searchText"),inStrRev(Session("searchText"),"/")+1)
				if isNumeric(theMonth) and isNumeric(theYear) then
					startDate = dateSerial(theYear,theMonth,1)
					endDate = dateSerial(theYear,theMonth+1,1-1)
					SQLsearch = " WHERE ( dateAdded BETWEEN '" & formatDate(startDate) & "' AND '" & formatDate(endDate) & "')"' AND activeRecord=true"
					rCountText = "<!-!> added in " & monthName(theMonth) & " of " & theYear & " on file."
					else
						badSearch = true
				end if
				else
					badSearch = true
			end if
			if badSearch then
				SQLsearch = " WHERE account.ID=0"
				rCountText = "Error searching for '" & Session("searchText") & "'.  Enter a proper month/year as: 1/2001"
			end if			
			monthYearSearch = " selected"
			
		case "activeRecord"
			SQLsearch = " WHERE account.activeRecord=1" & yearFilter
			rCountText = "<!-!> set as active" & yearFilterText & " on file."
			yearFilter = ""
			yearFilterText = " from all years"
			Session("searchText") = " " ' trick system to display results
			activeRecordSearch = " selected"
		
		case "inActiveRecord" ' from tools.asp also
			SQLsearch = " WHERE account.activeRecord=0"
			rCountText = "<!-!> marked as in-active from all years on file."
			yearFilter = ""
			yearFilterText = " from all years"
			Session("searchText") = " " ' trick system to display results
			inActiveRecordSearch = " selected"
			
		case "oldAccountsNoOrders" ' from tools.asp
			SQLsearch = " WHERE dateAdded < '" & formatDate(dateSerial(year(date),month(date())-2,day(date()))) & "'"' AND orderID is null"
			rCountText = "<!-!> older than 60 days and have no orders from all years on file."
			yearFilter = ""
			yearFilterText = " from all years"
			Session("searchText") = " " ' trick system to display results
		
		case else
	'		SQLsearch = " WHERE account.ID > 0 " & yearFilter ' show all
			SQLsearch = " WHERE account.ID > 0 AND activeRecord=1 " & yearFilter ' show all
			rCountText = "<!-!> marked as active " & yearFilterText & " on file."
			allRecords = true
	end select
	
	if not allRecords and Session("searchText") = "" then SQLsearch = " WHERE account.ID=0"
		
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
			orderBy = " ORDER BY account.ID " & sortOrder
		case "dateAdded"
			orderBy = " ORDER BY dateAdded " & sortOrder & ", account.ID " & sortOrder
		case "companyName"
			orderBy = " ORDER BY companyName " & sortOrder
		case "firstName"
			orderBy = " ORDER BY firstName " & sortOrder
		case "lastName"
			orderBy = " ORDER BY lastName " & sortOrder
		case "city"
			orderBy = " ORDER BY billCity " & sortOrder & ", dateAdded DESC"
		case "state"
			orderBy = " ORDER BY billState " & sortOrder & ", dateAdded DESC"
		case "phoneNum"
			orderBy = " ORDER BY phoneNum " & sortOrder
		case "groups"
			orderBy = " ORDER BY firstName, lastName"
		case "assmnts"
			orderBy = " ORDER BY firstName, lastName"
		case else
	'		orderBy = " ORDER BY lastName, firstName"
			orderBy = " ORDER BY firstName, lastName"
			sortBy = "firstName"
	'		sortBy = "lastName"
	end select

'	+++++	Prepare status message if needed
	select case Request.QueryString("msgCode")
		case "0"			
			msgText = "The ID# for that " & pageSingle & " is OK but the database record could not be found.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "1"
			msgText = "The ID# for that " & pageSingle & " could not be determined.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "2"
			msgText = "The " & pageSingle & " has been updated <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "3"
			msgText = "The new " & pageSingle & " has been added to the database <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "4"
			delText = Request.QueryString("delCount") & " " & pageMultiple & " have"
			if Request.QueryString("delCount") = "1" then delText = "1 " & pageSingle & " has"
			msgText = delText & " been de-activated <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "5" ' from follow_up_edit
			msgText = "A new " & pageSingle & " account has been created<br>from the group request lead <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "6" ' from follow_up_edit
			msgText = "The ID# for the " & pageSingle & " you want to convert could not be determined.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "7" ' from log_edit
			msgText = "To Add a new Group, first find the Group Leader that will be managing the new group.  Click on their name to display the 'Add a new Group' link.  If you do not see a group leader displayed on this list, do a search for the leader to see if they are in the database but just not currently 'active' before adding a duplicate group leader.<br>&nbsp;"
		case else
			msgText = ""
	end select

'	++++++	Items per page system
	if isNumeric(Request.QueryString("pageNum")) and Request.QueryString("pageNum") <> "" then
		pageNum = cInt(Request.QueryString("pageNum"))
			else
			pageNum = 1
	end if
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	pageInfoNewHtml = "<a href='" & frameName & "_edit.asp?ID=0'><img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18' border='0'></a>&nbsp;<a href='" & frameName & "_edit.asp?ID=0' class='linkMed'>Add a new " & pageSingle & "</a>"
'	pageInfoNewHtmlCust = "<a href='customers_edit.asp?ID=0'><img src='../images/system/icon_system_customers_new.gif' width='18' height='18' border='0'></a>&nbsp;<a href='customers_edit.asp?ID=0' class='linkMed'>Add a new customer</a>"
	
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<script src="/Scripts/jquery/js/jquery-1.8.2.js"></script>
<link rel='stylesheet' href='../styles.css' type='text/css'>
<style>
	#wrapper{
		display: none;
	}
</style>
</head>

<body bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>
<div id="wrapper">
<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='27'><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageIconHtml%></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfoNewHtml%><br>&nbsp;</td>
  </tr>

<form method='post' action='<%=frameName%>_update.asp?task=remove' id='deleteForm' name='deleteForm'>

<%	
  	call displayMsg(msgText) ' functions_record_display
  	
	SQL = "SELECT account.ID, account.accountType, account.dateAdded, account.activeRecord, account.firstName, account.lastName, account.email, accountInfo.billCity, accountInfo.billState, accountInfo.phoneNum, accountInfo.companyName FROM records.account LEFT JOIN records.accountInfo ON account.ID=accountInfo.ID"
'	2=Group Leader
	SQL = SQL & SQLsearch & " AND accountType=2 " & orderBy
	rCount = 0
	rsDB.CursorLocation = 3
	rsDB.Open SQL, recordsConn, 1,1
	if not rsDB.BOF AND not rsDB.EOF then ' record(s) found
		rCount = rsDB.recordcount
'		++++++	Items per page display
		glRowPageLen = ((pageNum-1) * session("recordsPerPage"))
'		if rCount > session("recordsPerPage") then rsDB.Move(((pageNum-1) * session("recordsPerPage")))' position cursor
		if rCount > session("recordsPerPage") and sortBy <> "assmnts" and sortBy <> "groups" then rsDB.Move(glRowPageLen)' position cursor
%>
		<tr class='tableHeading2'><!--
		  <td align='center' valign='bottom'><a href="javascript:sortColumn('ID')" class='tableHeadingLink'>Acc.<br>ID#</a></td>-->
		  <td align='center' valign='bottom'><a href="javascript:sortColumn('dateAdded')" class='tableHeadingLink'>Date<br>added</a></td>
		  <td width='20' align='center' valign='bottom'>&nbsp;</td>
		  <td width='200' align='left' valign='bottom'><a href="javascript:sortColumn('firstName')" class='tableHeadingLink'>First</a> / <a href="javascript:sortColumn('lastName')" class='tableHeadingLink'>last name</a></td>
		  <td align='left' valign='bottom'><a href="javascript:sortColumn('state')" class='tableHeadingLink'>State</a> / <a href="javascript:sortColumn('companyName')" class='tableHeadingLink'>Company Name</a></td>
		  <td width='200' align='center' valign='bottom'><a href="javascript:sortColumn('phoneNum')" class='tableHeadingLink'>Phone #</a></td>
		  <td width='50' align='center' valign='bottom' class='tableHeadingLink'><a href="javascript:sortColumn('groups')" class='tableHeadingLink'>Groups</a><br><a href="javascript:sortColumn('assmnts')" class='tableHeadingLink'>[assmnts.]</a></td>
		  <td width='20' align='center' valign='bottom'>&nbsp;</td>
		  <td width='20' align='center' valign='bottom'>&nbsp;</td>
		  <td width='20'>&nbsp;</td><!-- help icon -->
		</tr>
<%
		call (hr) ' functions_record_display, Draw a horizontal rule
		rowFormat = "tableFont"
		glRowLen = -1 'initialize row length counter
		Do While Not rsDB.EOF
			ID = rsDB("ID")
			IDLink = "<a href='" & frameName & "_edit.asp?ID=" & ID & "' class='tableLink'>" & ID & "</a>"
			
			dateAdded = FormatDateTime(rsDB("dateAdded"),vbshortdate)' ../ssi/functions_record_display
			
			addOrderIconLink = "<a href='orders_edit.asp?orderID=0&ID=" & ID & "'><img src='../images/system/icon_system_orders_new.gif' width='18' height='18' border='0' alt='Add a new order'></a>"
			editRecordIconLink = "<a href='" & frameName & "_edit.asp?ID=" & ID & "'><img src='../images/system/icon_system_leaders_edit.gif' width='18' height='18' border='0' alt='Edit leader'></a>"

			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			if isNull(firstName) and isNull(lastName) then firstName = "No name on file"
			
			fullName = firstName & "&nbsp;" & lastName
			if sortBy = "lastName" then
				fullName = lastName & ", " & firstName
			end if
			sortName = fullName
			if len(fullName) > 38 then fullName = left(fullName,37) & ".."
		'	if rsDB("accountType") = 2 then fullName = "<font color='#009900'>" & fullName & "</font>" ' area rep
			if rsDB("activeRecord") = 0 then fullName = "<strike>" & fullName & "</strike>"
			fullNameLink = "<a href='" & frameName & "_edit.asp?ID=" & ID & "' class='tableLink'>" & fullName & "</a>"

			billCity = addSpace(rsDB("billCity"))
			cityState = billCity
			billState = rsDB("billState")
			if not isNull(billState) then
				cityState = billCity & ", " & left(billState,2)
			'	if sortBy = "state" then
			'		cityState = billState & ", " & billCity
			'	end if
			end if
			
			col3html = cityState
			if not isNull(billState) then col3html = billState & ", "
			col3html = col3html & rsDB("companyName")
			col3htmlLink = "<a href='" & frameName & "_edit.asp?ID=" & ID & "' class='tableLink'>" & col3html & "</a>"

			phoneNum = addSpace(rsDB("phoneNum")) ' ../ssi/functions_record_display - &nbsp;
				 
			emailLinkIcon = addSpace(rsDB("email")) ' ../ssi/functions_record_display - &nbsp;
			if emailLinkIcon <> "&nbsp;" then emailLinkIcon = "<a href='mailto:" & emailLinkIcon & "?subject=" & Application("companyName") & "'><img src='../images/system/icon_envelope.gif' border='0' alt='Email " & firstName & " " & lastName & "'></a>"
			
'			Find the number of log entries assigned to this leader (group count)
			logCount = 0
			rsDB2.Open "SELECT COUNT(logID) AS logCount FROM log.info WHERE ID=" & ID, logConn,0,1 ' AND activeRecord=true
			if not rsDB2.BOF and not rsDB2.EOF then logCount = CInt(rsDB2("logCount"))
			rsDB2.close
			if IsNull(logCount) or logCount=Null or logCount="" then logCount=0
		'	logCountHtml = logCount ' default to display the count #
			logCountHtml = "<a href='log.asp?search=yes&searchField=ID&searchText=" & ID & "' class='tableLink'>" & logCount & "</a>"

			if logCount = 0 then ' display 0 in red
				logCountHtml = "<font color='#990000'>" & logCount & "</font>"
			end if
			
			if logCount = 1 then ' display and link
			'	storeID = getStoreIDfromMemberID(ID)
			'	logCountHtml = addSpace(storeID) ' ../ssi/functions_record_display - &nbsp;
			'	if storeID = "0" then logCountHtml = "&nbsp;"
			'	if logCountHtml <> "&nbsp;" then logCountHtml = "<a class='tableLink' href='groups_display.asp?groupCode=" & groupCode & "'>" & logCount & "</a>"
			end if
			
			'get assessment count
			totSQL = "select sum(ISNULL(asicount,0)) as asicnttot, sum(ISNULL(oasicount,0)) as oasicnttot, sum(ISNULL(asi360count,0)) as asi360cnttot, sum(ISNULL(aspasicount,0)) as aspasicnttot, sum(ISNULL(aspoasicount,0)) as aspoasicnttot, sum(ISNULL(aspasi360count,0)) as aspasi360cnttot, sum(ISNULL(assetcount,0)) as assetcnttot, sum(ISNULL(assettaskcount,0)) as assettaskcnttot, sum(ISNULL(assetposcount,0)) as assetposcnttot FROM log.info i INNER JOIN log.infoinfo ii on i.logid=ii.logid where id = " & ID
			rTotAssess = 0
			rsDBTot.Open totSQL, logConn, 1,1
			if not rsDBTot.BOF AND not rsDBTot.EOF then ' record(s) found
				if not isNull(rsDBTot("asicnttot")) then
					rTotAssess = CInt(rsDBTot("asicnttot")) + CInt(rsDBTot("oasicnttot")) + CInt(rsDBTot("asi360cnttot")) + CInt(rsDBTot("aspasicnttot")) + CInt(rsDBTot("aspoasicnttot")) + CInt(rsDBTot("aspasi360cnttot"))+ CInt(rsDBTot("assetcnttot")) + CInt(rsDBTot("assettaskcnttot")) + CInt(rsDBTot("assetposcnttot"))
				end if
			end if
			if IsNull(rTotAssess) or rTotAssess=Null or rTotAssess="" then rTotAssess=0
			if rTotAssess = 0 then ' display 0 in red
				rTotAssessHtml = "<font color='#990000'>" & rTotAssess & "</font>"
			else
				rTotAssessHtml = rTotAssess
				if logCount > 0 then rTotAssessHtml = "<a href='log.asp?search=yes&searchField=ID&searchText=" & ID & "' class='tableLink'>" & rTotAssess & "</a>"
			end if

			delLink = "<a href='javascript:addDel(" & ID & ")' onMouseOver='delHov(" & ID & ")' onMouseOut='delOut(" & ID & ")'><img src='../images/system/icon_delete.gif' name='del" & ID & "' width='20' height='20' border='0' alt='Select this " & pageSingle & " to be deleted'></a>"
			if not session("adminAccess") then delLink = "&nbsp;"
			if not CBool(rsDB("activeRecord")) then delLink = "&nbsp;"

			'build group leader row
			glRow =         "<tr class='" & rowFormat & "'>" & chr(10)
'			glRow = glRow & "<td align='right'>" & IDLink & "&nbsp;</td>" & chr(10)
			glRow = glRow & "<td height='18' align='right'>" & dateAdded & "&nbsp;</td>" & chr(10)
			glRow = glRow & "<td>" & editRecordIconLink & "</td>" & chr(10)
			glRow = glRow & "<td>" & fullNameLink & "</td>" & chr(10)
			glRow = glRow & "<td>" & col3htmlLink & "</td>" & chr(10)
			glRow = glRow & "<td align='right' width='100'>" & phoneNum & "&nbsp;&nbsp;</td>" & chr(10)
'			glRow = glRow & "<td>" & addOrderIconLink & "</td>" & chr(10)
			glRow = glRow & "<td align='right'>" & logCountHtml & " [" & rTotAssessHtml & "]</td>" & chr(10)
			glRow = glRow & "<td>" & addOrderIconLink & "</td>" & chr(10)
			glRow = glRow & "<td>" & emailLinkIcon & "</td>" & chr(10)
			glRow = glRow & "<td><input type='hidden' name='box" & ID & "' value='false'>" & delLink & "</td>" & chr(10)
			glRow = glRow & "</tr>" & chr(10)
			
			'build group leader row sort array, which contains sort criteria and glRow
			glRowLen = glRowLen+1
			glRowArray( glRowLen,0 ) = logCount: glRowArray( glRowLen,1 ) = rTotAssess: glRowArray( glRowLen,2 ) = sortName	
			glRowArray( glRowLen,3 ) = glRow
			
			if rowFormat = "tableFont" then
				rowFormat = "tableFont2"
				else
					rowFormat = "tableFont"
			end if
			if not rsDBTot.BOF AND not rsDBTot.EOF then rsDBTot.Close
						
			rsDB.MoveNext
			itemCount = itemCount + 1
			if itemCount => session("recordsPerPage") and sortBy <> "assmnts" and sortBy <> "groups" then exit do
  		Loop
	end if
	rsDB.Close
	set rsDBTot = nothing
  	set rsDB2 = nothing
	set rsDB = Nothing
	
	'output group leader rows
	if sortBy = "assmnts" or sortBy = "groups" then glBegRow=glRowPageLen: glEndRow=session("recordsPerPage")+glRowPageLen-1
	select case sortBy
		case "groups" 'sort by groups, then assessments, then name
			glRowOutput = Sort3Way ( glRowArray, 0, 1, 2, not(lowHigh), glRowLen ) 'multi-dimension array, 1st sort, 2nd sort, 3rd sort, desc sort, array length
		case "assmnts" 'sort by assessments, then groups, then name
			glRowOutput = Sort3Way ( glRowArray, 1, 0, 2, not(lowHigh), glRowLen ) 'multi-dimension array, 1st sort, 2nd sort, 3rd sort, desc sort, array length
		case else
			glRowOutput = glRowArray
	end select

	if sortBy = "assmnts" or sortBy = "groups" then
'		for glr = 0 to glRowLen
		for glr = glBegRow to glEndRow
		  response.write( glRowOutput( glr,3 ) ) 'output each group leader table row
		next
	else
		for glr = 0 to glRowLen
		  response.write( glRowOutput( glr,3 ) ) 'output each group leader table row
		next
	end if
	
	call (hr) ' functions_record_display, Draw a horizontal rule
%>

</table>
</center></div>

<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
<%	
	colSpan = 1
	call showRecordCount(rCount,pageSingle,pageMultiple,rCountText,allRecords,frameName)' ../ssi/functions_record_display  6/11/2002
	
'	++++++	Items per page display
	if rCount > session("recordsPerPage") then
		call showPages(rCount,session("recordsPerPage"),pageNum,frameName) ' functions_record_display
	end if
%>
  <tr>
	<td align='right'>&nbsp;<a href="javascript:deleteSelected();" onMouseOver="sendHov();" onMouseOut="sendOut();"><img src='../images/spacer.gif' name="delSelected" width="100" height="22" border='0'></a></td>
  </tr>
		
  </form>
		
  <tr>
	<td height='22'>
	  <form method='post' action='<%=frameName%>.asp?search=yes' id='searchForm' name='searchForm'>
	  <input type='hidden' name='sortBy' value='<%=sortBy%>'>
	  <input type='hidden' name='lowHigh' value='<%=lowHigh%>'>&nbsp;Search:&nbsp;
	    <select class='selectFieldFormat' name='searchField' onChange='document.searchForm.searchText.focus();'>
		  <option value='select'>- Select a field</option>
		  <option value='accountID' <%=accountIDSearch%>>ID#</option>
		  <option value='fullName' <%=fullNameSearch%>>Name</option>
		  <option value='companyName' <%=companyNameSearch%>>Company name</option>
		  <option value='email' <%=emailSearch%>>Email address</option>
		  <option value='inActiveRecord' <%=inActiveRecordSearch%>>In-Active Group Leaders</option>
		  <option value='activeRecord' <%=activeRecordSearch%>>Active Group Leaders</option>
		  <option value='city' <%=citySearch%>>City</option>
		  <option value='state' <%=stateSearch%>>State</option>
		  <option value='phoneNum' <%=phoneNumSearch%>>Phone number</option>
		  <option value='dateAdded' <%=dateAddedSearch%>>Date added</option>
		  <option value='year' <%=yearSearch%>>Year added</option>
		  <option value='monthYear' <%=monthYearSearch%>>Month/year added</option>
		</select>&nbsp;for:&nbsp;<input class='searchTextFormat' name='searchText' size='12' value='<%=session("searchText")%>'>&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:document.searchForm.submit();' class='tableHeadingLink'>Do the search</a></td>
  </tr>
  
  </form>
  
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

<script type="text/javascript">
$(document).ready(function () {
    $('#wrapper').fadeIn(400).removeClass('hidden');
});
</script>
</div>
</body>
</html>
