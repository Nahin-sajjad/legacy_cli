<%
'	4/30/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 2.0 5/10/2006
'	accountTypeCount, accountTypeLowerBound, accountTypeExclude set in ssi/functions_leads.asp

'	This page of the leads component must be updated to use the accountType ID and names

		session("leadYear") = cStr(year(date()))
		
	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_leads.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "lead"
	pageMultiple = "leads"
	rCountText = "<!-!> on file."'	<!-!> is replaced on display
	frameName = "leads"
	tableWidth = 600
	colSpan = 8

'	accountType info set in ssi/functions_leads.asp	
	pageTitle = "New Group Requests"

	set rsDB = Server.CreateObject("ADODB.Recordset")	
	
	task = Request.QueryString("task")
	ID = Request.QueryString("ID")
	
'	verifyReviewed() and verifyContacted() must be used with pre-qualify display pages
	if task = "markasreviewed" then
		rsDB.Open "SELECT leadInfo.ID FROM records.leadInfo WHERE ID=" & ID, recordsConn,1,3
		if rsDB.bof and rsDB.EOF then ' no record - create a new one
			rsDB.close
			rsDB.Open "records.leadInfo", recordsConn, 1, 3
			rsDB.addNew
			rsDB("ID") = ID
			rsDB.Update
		end if
		rsDB.Close
		rsDB.Open "UPDATE records.leadInfo SET reviewDate='" & formatDate(date()) & "' WHERE ID=" & ID, recordsConn,1,3
		rsDB.Open "UPDATE records.leadInfo SET reviewAdminID=" & session("adminID") & " WHERE ID=" & ID, recordsConn,1,3
	end if
	
'	if task = "markascontacted" then
'		rsDB.Open "UPDATE leadInfo SET contactedDate1=#" & date() & "# WHERE ID=" & ID, recordsConn,1,3
'		rsDB.Open "UPDATE leadInfo SET contactedByAdminID1=" & session("adminID") & " WHERE ID=" & ID, recordsConn,1,3
'		rsDB.Open "UPDATE leadInfo SET contactedMethod1=2 WHERE ID=" & ID, recordsConn,1,3 ' 2=by phone
'	end if
	
'	+++++	Set up record count text
	if lcase(session("leadYear")) <> "all" then
	'	yearFilter = " AND (dateAdded >= #1/1/" & session("leadYear") & "# AND dateAdded <= #12/31/" & session("leadYear") & "#)"
		yearFilter = " AND (dateUpdated >= '" & session("leadYear") & "-01-01' AND dateUpdated <= '" & session("leadYear") & "-12-31')"
		yearFilterText = " from the year " & session("leadYear")
		else
			yearFilterText = " from all years"
	end if

'	+++++	Determine search state
'			Filter also 5/10/6
	select case Request.QueryString("search")
		case "yes"
			Session("searchField") = Request.Form("searchField") ' look for form field first
			Session("searchText") = Request.Form("searchText") ' look for form field first
			Session("searchFilter") = Request.Form("searchFilter") ' look for form field first ' 5/10/6
			if Request.QueryString("searchField") <> "" then Session("searchField") = Request.QueryString("searchField")
			if Request.QueryString("searchText") <> "" then Session("searchText") = Request.QueryString("searchText")
			if Request.QueryString("searchFilter") <> "" then Session("searchFilter") = Request.QueryString("searchFilter") ' 5/10/6
		case "hold"
			Session("searchField") = Session("searchField")
			Session("searchText") = Session("searchText")
			Session("searchFilter") = Session("searchFilter") ' 5/10/6
		case else
			Session("searchField") = ""
			Session("searchText") = ""
			Session("searchFilter") = "" ' 5/10/6
	end select
	
	session("searchText") = trim(replace(Session("searchText"),chr(34),"")) ' remove " from SQL statement
	
	if Session("searchText") <> "" and isNumeric(Session("searchText")) and Session("searchField") <> "year" then Session("searchField") = "accountID"

'	+++++	Set up search criteria for SQL SELECT statement
	select case Session("searchField")
		case "accountID"
			SQLsearch = " WHERE account.ID LIKE ""%" & Session("searchText") & "%"""' AND activeRecord=true"
			rCountText = "<!-!> with '" & Session("searchText") & "' as a lead account ID number on file."
			accountIDSearch = " selected"

		case "fullName"
			if inStr(Session("searchText")," ") > 1 then
				firstName = left(Session("searchText"),inStr(Session("searchText")," ")-1)
				lastName = mid(Session("searchText"),inStr(Session("searchText")," ")+1)
				SQLsearch = " WHERE (firstName LIKE ""%" & firstName & "%"" AND lastName LIKE '""%" & lastName & "%""')"' AND activeRecord=true"
				else
					SQLsearch = " WHERE (firstName LIKE '%" & Session("searchText") & "%' OR lastName LIKE '%" & Session("searchText") & "%' OR account.ID LIKE '%" & Session("searchText") & "%')"' AND activeRecord=true"
			end if
			rCountText = "<!-!> with '" & Session("searchText") & "' in the name on file."
			fullNameSearch = " selected"
			sortBy = "lastName"
			
		case "email"
			SQLsearch = " WHERE email LIKE ""%" & Session("searchText") & "%"""' AND activeRecord=true"
			rCountText = "<!-!> with '" & Session("searchText") & "' in the email address on file."
			emailSearch = " selected"
			sortBy = "firstName"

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
				SQLsearch = " WHERE dateAdded='" & formatDate(Session("searchText")) & "' AND"' activeRecord=true"
				rCountText = "<!-!> added '" & Session("searchText") & "' on file."
				else
					SQLsearch = " WHERE account.ID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Please enter a proper date in the format month/day/year."
			end if	
			dateAddedSearch = " selected"

		case "year"
			if isNumeric(Session("searchText")) then
				startDate = formatDate(dateSerial(Session("searchText"),1,1))
				endDate = formatDate(dateSerial(Session("searchText"),12,31))
				SQLsearch = " WHERE ( dateAdded BETWEEN '" & startDate & "' AND '" & endDate & "')"' AND activeRecord=true"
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
					startDate = formatDate(dateSerial(theYear,theMonth,1))
					endDate = formatDate(dateSerial(theYear,theMonth+1,1-1))
					SQLsearch = " WHERE ( dateAdded BETWEEN '" & startDate & "' AND '" & endDate & "')"' AND activeRecord=true"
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
		
		case "inActiveRecord" ' from tools.asp also
			SQLsearch = " WHERE account.activeRecord=false"
			rCountText = "<!-!> marked as in-active from all years on file."
			yearFilter = ""
			yearFilterText = " from all years"
			Session("searchText") = " " ' trick system to display results
			inActiveRecordSearch = " selected"
			
		case else
			SQLsearch = " WHERE account.ID > 0 AND activeRecord=1" & yearFilter ' show all
			rCountText = "<!-!>" & yearFilterText & " on file."
			allRecords = true
	end select
	
	if not allRecords and Session("searchText") = "" then SQLsearch = " WHERE account.ID=0"
	
'	+++++	Set up filter 5/10/6
'	Response.Write("<br>searchFilter=" & Request.form("searchFilter") )
	if isNumeric(session("searchFilter")) and session("searchFilter") <> "" and session("searchFilter") <> "0" then ' apply the filter
		SQLfilter = " AND accountType=" & session("searchFilter")
		filterText = "<br>Only <b>'" & getAccountTypeText(session("searchFilter")) & "'</b> are being displayed."
		searchFilterText = ":&nbsp;&nbsp;<b>" & getAccountTypeText(session("searchFilter")) & "</b>"
		
		allRecords = false
		else ' set default - display all
			SQLfilter = " AND (accountType >= " & accountTypeLowerBound & " AND accountType <> " & accountTypeExclude & " AND accountType <> " & accountTypeExclude2 & ")"
	end if
	
'	+++++	Set up status filter
	statusField = Request.Form("statusField")
	if Request.QueryString("statusField") <> "" then statusField = Request.QueryString("statusField")
'	Response.Write("<br>statusField=" & statusField )
		
	if isNumeric(statusField) and statusField <> "" and statusField <> "0" then ' apply the filter
		select case statusField
			case "1"
				SQLfilter2 = " AND leadInfo.reviewDate IS NULL"
				filterText2 = "<br>Only <b>'Un-Reviewed'</b> leads are being displayed."
				
			case "2"
				SQLfilter2 = " AND (leadInfo.reviewDate IS NOT NULL AND leadInfo.contactedDate1 IS NULL AND leadInfo.contactedDate2 IS NULL)"
				filterText2 = "<br>Only leads marked as <b>'reviewed'</b> are being displayed."
				
			case "3"
				SQLfilter2 = " AND (leadInfo.contactedDate1 IS NOT NULL OR leadInfo.contactedDate2 IS NOT NULL)"
				filterText2 = "<br><b>'Contacted'</b> leads are being displayed."
				
			case "4"
				SQLfilter2 = " AND (leadInfo.contactedDate1 IS NOT NULL AND leadInfo.contactedDate2 IS NULL)"
				filterText2 = "<br>Leads <b>'contacted only once'</b> are being displayed."
				
			case "5"
				SQLfilter2 = " AND (leadInfo.contactedDate1 IS NOT NULL AND leadInfo.contactedDate2 IS NOT NULL)"
				filterText2 = "<br>Leads <b>'contacted twice'</b> are being displayed."
					
			case "6"
				SQLfilter2 = " AND (leadInfo.reviewDate IS NOT NULL OR leadInfo.contactedDate1 IS NOT NULL OR leadInfo.contactedDate2 IS NOT NULL)"
				filterText2 = "<br>Only leads marked as <b>'reviewed' or 'contacted'</b> are being displayed."
			
			case else
				SQLfilter2 = ""
		end select
		
		allRecords = false
		else ' set default
			SQLfilter2 = ""
	end if
	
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
		case "firstName"
			orderBy = " ORDER BY firstName " & sortOrder
		case "lastName"
			orderBy = " ORDER BY lastName " & sortOrder
		case "reviewDate"
			orderBy = " ORDER BY reviewDate " & sortOrder
		case "accountType"
			orderBy = " ORDER BY accountType " & sortOrder
		case "city"
			orderBy = " ORDER BY billCity " & sortOrder & ", dateAdded DESC"
		case "state"
			orderBy = " ORDER BY billState " & sortOrder & ", dateAdded DESC"
		case "phoneNum"
			orderBy = " ORDER BY phoneNum " & sortOrder
		case else
	'		orderBy = " ORDER BY reviewDate ASC, dateAdded DESC, firstName ASC"
			orderBy = " ORDER BY dateAdded DESC, firstName ASC"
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
'			msgText = delText & " been deleted <font color='#009900'>successfully</font>.<br>&nbsp;"
			msgText = delText & " been de-activated <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "5" ' from follow_up_edit.asp
			msgText = "New lead records cannot be created through the lead follow up system.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "6" ' from follow_up_edit.asp or leads_edit.asp	
			msgText = "Editing that account type through the leads system is not allowed.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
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
'	pageInfoNewHtml = "<img src='../images/spacer.gif' width='18' height='18'>"
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
//	verifyReviewed() and verifyContacted() must be used with lead display pages
//	must add ASP code to page also

	function verifyReviewed(ID) {
		if (confirm('This will mark this lead as reviewed on <%=date%> by <%=session("adminFullName")%>.  Do you want to proceed?')) {
		//	window.location.href='<%=frameName%>.asp?search=hold&task=markasreviewed&ID=' + ID;
			document.filterForm.action='<%=frameName%>.asp?search=hold&task=markasreviewed&ID=' + ID;
			document.filterForm.submit();
			}
		} // verifyReviewed

	function verifyContacted(ID) { // must be used with pre-qualify display pages
		if (confirm('This will mark this lead as contacted by phone on <%=date%> by administrator <%=session("adminFullName")%>.  Do you want to proceed?')) {
		//	window.location.href='<%=frameName%>.asp?search=hold&task=markascontacted&ID=' + ID;
			document.filterForm.action='<%=frameName%>.asp?search=hold&task=markascontacted&ID=' + ID;
			document.filterForm.submit();
			}
		} // verifyContacted
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>' border='0'>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='27'><%=pageTitle & searchFilterText%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageIconHtml%></td>
  </tr>
  
  <form method='post' action='<%=frameName%>.asp?search=yes' id='filterForm' name='filterForm'>
	<input type='hidden' name='sortBy' value='<%=sortBy%>'>
	<input type='hidden' name='lowHigh' value='<%=lowHigh%>'>
	<input type='hidden' name='searchField' value="<%=Session("searchField")%>">
	<input type='hidden' name='searchText' value="<%=Session("searchText")%>">
	  
  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'></td>
  </tr>
  <tr>
	<td colspan='2'><%=pageInfoNewHtml%></td>
	<td colspan='<%=colSpan-2%>' align='right'>Filter by:&nbsp;<%
	
	Response.Write("<select class='selectFieldFormat' name='searchFilter' onChange='document.filterForm.submit();'>" & chr(10))
	Response.Write("<option value=''>- Select a lead account type</option>" & chr(10))

	for c = accountTypeLowerBound to accountTypeCount
		if c <> accountTypeExclude and c <> accountTypeExclude2 then
			Response.Write("<option value='" & c & "'")
			if cStr(session("searchFilter")) = cStr(c) then Response.Write(" selected")
			Response.Write(">" & getAccountTypeText(c) & "</option>" & chr(10))
		end if
	next
	
	Response.Write("<option value=''>- Show all lead account types</option>" & chr(10))
	Response.Write("</select>&nbsp;")
	
	if isNull(statusField) or statusField = "" then statusField = 0
	%></td>
  </tr>
  <tr>
	<td colspan='2'></td>
	<td colspan='<%=colSpan-2%>' align='right'>Review status:&nbsp;<select class='selectFieldFormat' name='statusField' onChange='document.filterForm.submit();'>
		<option value=''>- Select a lead status</option>
		<option value='1'<%if statusField = "1" then Response.Write(" selected")%>>Un-reviewed leads</option>
		<option value='2'<%if statusField = "2" then Response.Write(" selected")%>>Reviewed only leads</option>
		<option value='3'<%if statusField = "3" then Response.Write(" selected")%>>Contacted leads</option>
		<option value='4'<%if statusField = "4" then Response.Write(" selected")%>>Contacted only once leads</option>
		<option value='5'<%if statusField = "5" then Response.Write(" selected")%>>Contacted twice leads</option>
		<option value='6'<%if statusField = "6" then Response.Write(" selected")%>>Reviewed or contacted leads</option>
		<option value=''>- Show all leads</option>
	  </select>&nbsp;</td>
  </tr>
</form>

  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  
<form method='post' action='<%=frameName%>_update.asp?task=remove' id='deleteForm' name='deleteForm'>

<%	
  	call displayMsg(msgText) ' ../ssi/functions_record_display
  
	SQL = "SELECT account.ID, account.accountType, account.dateAdded, account.activeRecord, account.firstName, account.lastName, account.email, accountInfo.billCity, accountInfo.billState, accountInfo.phoneNum, leadInfo.reviewDate, leadInfo.contactedDate1 FROM ((records.account LEFT JOIN records.accountInfo ON account.ID=accountInfo.ID) LEFT JOIN records.leadInfo ON account.ID=leadInfo.ID)"
	SQL = SQL & SQLsearch & SQLfilter & SQLfilter2 & orderBy
'	Response.Write("<br>SQL=" & SQL )
	rCount = 0
	rsDB.CursorLocation = 3
	rsDB.Open SQL, recordsConn, 1,1
	if not rsDB.BOF AND not rsDB.EOF then 'record(s) found
		rCount = rsDB.recordcount
'		++++++	Items per page display
		if rCount > session("recordsPerPage") then rsDB.Move(((pageNum-1) * session("recordsPerPage")))' position cursor
%>
		<tr class='tableHeading'>
		  <td align='center' valign='bottom' width='60'><a href="javascript:sortColumn('dateAdded')" class='tableHeadingLink'>Date<br>added</a></td>
		  <td align='left' valign='bottom'><a href="javascript:sortColumn('firstName')" class='tableHeadingLink'>First</a> / <a href="javascript:sortColumn('lastName')" class='tableHeadingLink'>last name</a></td>
		  <td align='center' valign='bottom'><a href="javascript:sortColumn('reviewDate')" class='tableHeadingLink'>Review<br>date</a></td>
		  <td align='center' valign='bottom' width='90'><a href="javascript:sortColumn('accountType')" class='tableHeadingLink'>Account<br>type</a></td>
		  <td align='left' valign='bottom'>&nbsp;<a href="javascript:sortColumn('city')" class='tableHeadingLink'>City</a> / <a href="javascript:sortColumn('state')" class='tableHeadingLink'>state</a></td>
		  <td width='120' align='center' valign='bottom' width='120'><a href="javascript:sortColumn('phoneNum')" class='tableHeadingLink'>Phone #</a></td>
		  <td width='20' align='left' valign='bottom'>&nbsp;</td>
		  <td width='20'>&nbsp;</td><!-- help icon -->
		</tr>
<%		
		call (hr) ' functions_record_display
		
		rowFormat = "tableFont"
		Do While Not rsDB.EOF
			ID = rsDB("ID")
			dateAdded = setDateV2(rsDB("dateAdded"))' ../ssi/functions_record_display

			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			if isNull(firstName) and isNull(lastName) then firstName = "No name on file"
			
			fullName = firstName & "&nbsp;" & lastName
			if sortBy = "lastName" then
				fullName = lastName & ", " & firstName
			end if
			if len(fullName) > 38 then fullName = left(fullName,37) & ".."
			if not(CBool(rsDB("activeRecord"))) then fullName = "<strike>" & fullName & "</strike>"
'			fullNameLink = "<a href='" & frameName & "_edit.asp?ID=" & ID & "' class='tableLink'>" & fullName & "</a>"
			fullNameLink = "<a href='follow_up_edit.asp?ID=" & ID & "' class='tableLink'>" & fullName & "</a>"
'			IDLink = "<a href='" & frameName & "_edit.asp?ID=" & ID & "' class='tableLink'>" & ID & "</a>"
			IDLink = "<a href='follow_up_edit.asp?ID=" & ID & "' class='tableLink'>" & ID & "</a>"
			
			reviewDateHtml = "<a href='javascript:verifyReviewed(" & ID & ");' class='payLink'><font color='#990000'>Mark As<br>Reviewed</a>"
			if isDate(rsDB("reviewDate")) then
				reviewDateHtml = "<font color='#009900'>" & setDateV2(rsDB("reviewDate")) & "</font>"
			end if
			
			accountType = rsDB("accountType")
			accountTypeHtml = getAccountTypeText(accountType) ' functions_extras
			accountTypeLink = "<a href='" & frameName & ".asp?search=yes&searchFilter=" & accountType & "' class='tableLink'>" & accountTypeHtml & "</a>"
									
	'		contactedDateHtml = "<a href='javascript:verifyContacted(" & ID & ");' class='payLink'><font color='#990000'>Not contacted<br>Contact now</a>"
	'		if isDate(rsDB("contactedDate1")) then
	'			contactedDateHtml = "<font color='#009900'>Contacted " & rsDB("contactedDate1") & "</font>"
	'		end if
			
			billCity = addSpace(rsDB("billCity"))' ../ssi/functions_record_display - &nbsp;
			billState = rsDB("billState")
			if not isNull(billState) then billCity = billCity & ", " & left(billState,2)
			
			phoneNum = addSpace(rsDB("phoneNum"))' ../ssi/functions_record_display - &nbsp;
			
			emailLink = addSpace(rsDB("email"))' ../ssi/functions_record_display - &nbsp;
			if emailLink <> "&nbsp;" then emailLink = "<a href='mailto:" & emailLink & "?subject=" & Application("companyName") & "'><img src='../images/system/icon_envelope.gif' border='0' alt='Email " & firstName & " " & lastName & "'></a>"

			delLink = "<a href='javascript:addDel(" & ID & ")' onMouseOver='delHov(" & ID & ")' onMouseOut='delOut(" & ID & ")'><img src='../images/system/icon_delete.gif' name='del" & ID & "' width='20' height='20' border='0' alt='Select this " & pageSingle & " to be deleted'></a>"
			if not session("adminAccess") then delLink = "&nbsp;"
			if not CBool(rsDB("activeRecord")) then delLink = "&nbsp;"
				
			Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
			Response.Write("  <td height='20' align='right'>&nbsp;" & dateAdded & "&nbsp;</td>" & chr(10))
			Response.Write("  <td>" & fullNameLink & "</td>" & chr(10))
			Response.Write("  <td align='center'>" & reviewDateHtml & "</td>" & chr(10))
			Response.Write("  <td align='center'>" & accountTypeLink & "</td>" & chr(10))
			Response.Write("  <td>&nbsp;" & billCity & "</td>" & chr(10))
			Response.Write("  <td align='right'>" & phoneNum & "&nbsp;</td>" & chr(10))
			Response.Write("  <td>" & emailLink & "</td>" & chr(10))
			Response.Write("  <td><input type='hidden' name='box" & ID & "' value='false'>" & delLink & "</td>" & chr(10))
			Response.Write("</tr>" & chr(10))
			
			if rowFormat = "tableFont" then
				rowFormat = "tableFont2"
				else
					rowFormat = "tableFont"
			end if
						
			rsDB.MoveNext
			itemCount = itemCount + 1
			if itemCount => session("recordsPerPage") then exit do
  		Loop
	end if
	rsDB.Close
	set rsDB = Nothing
	call (hr) ' functions_record_display
%>

</table>
</center></div>

<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
<%
	colSpan = 1
	call showRecordCount(rCount,pageSingle,pageMultiple,rCountText & filterText & filterText2,allRecords,frameName)' ../ssi/functions_record_display  6/11/2002
	
'	++++++	Items per page display
	if rCount > session("recordsPerPage") then
		call showPages(rCount,session("recordsPerPage"),pageNum,frameName) ' ../ssi/functions_record_display
	end if
%>
  <tr>
	<td align='right'>&nbsp;<a href="javascript:deleteSelected();" onMouseOver="sendHov();" onMouseOut="sendOut();"><img src='../images/spacer.gif' name="delSelected" width="100" height="22" border='0'></a></td>
  </tr>
		
  </form>

<script language="JavaScript">
<!--
	function checkSearch(ID) { // must be used with pre-qualify display pages
		if (document.searchForm.searchField.options[document.searchForm.searchField.selectedIndex].value == 'noSearch') {
			document.searchForm.searchText.value = '';
	//		document.searchForm.submit();
			} else {
				document.searchForm.searchText.focus();
				}
		} // verifyContacted
//-->
</script>

  <tr>
	<td height='22'>
	  <form method='post' action='<%=frameName%>.asp?search=yes' id='searchForm' name='searchForm'>
	  <input type='hidden' name='sortBy' value='<%=sortBy%>'>
	  <input type='hidden' name='lowHigh' value='<%=lowHigh%>'>&nbsp;Search:&nbsp;
	    <select class='selectFieldFormat' name='searchField' onChange='javascript:checkSearch();'>
		  <option value='select'>- Select a field</option>
		  <option value='accountID' <%=accountIDSearch%>>Lead ID#</option>
		  <option value='fullName' <%=fullNameSearch%>>Lead name</option>
		  <option value='email' <%=emailSearch%>>Email address</option>
		  <option value='inActiveRecord' <%=inActiveRecordSearch%>>In-Active leads</option>
		  <option value='city' <%=citySearch%>>City</option>
		  <option value='state' <%=stateSearch%>>State</option>
		  <option value='phoneNum' <%=phoneNumSearch%>>Phone number</option>
		  <option value='dateAdded' <%=dateAddedSearch%>>Date lead added</option>
		  <option value='year' <%=yearSearch%>>Year lead added</option>
		  <option value='monthYear' <%=monthYearSearch%>>Month/year lead added</option>
		  <option value='noSearch'>- Show all leads</option>
		</select>&nbsp;for:&nbsp;<input class='searchTextFormat' name='searchText' size='12' value='<%=session("searchText")%>'>&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:document.searchForm.submit();' class='tableHeadingLink'>Do the search</a></td>
  </tr>
	<td colspan='<%=colSpan%>'></td>
  </tr>
  <tr class='tableHeading'>
	<td colspan="<%=colSpan%>">&nbsp;Filter by:&nbsp;&nbsp;&nbsp;<%
	
'	if isNull(searchFilter) or searchFilter = "" then searchFilter = 0
	Response.Write("<select class='selectFieldFormat' name='searchFilter' onChange='document.searchForm.submit();'>" & chr(10))
	Response.Write("<option value=''>- Select a lead account type</option>" & chr(10))

	for c = accountTypeLowerBound to accountTypeCount
		if c <> accountTypeExclude and c <> accountTypeExclude2 then
			Response.Write("<option value='" & c & "'")
			if cStr(Session("searchFilter")) = cStr(c) then Response.Write(" selected")
			Response.Write(">" & getAccountTypeText(c) & "</option>" & chr(10))
		end if
	next
	
	Response.Write("<option value=''>- Show all lead account types</option>" & chr(10))
	Response.Write("</select>&nbsp;")
	
	%></td>
  </tr>
  </form>
	
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
