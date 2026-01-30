<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 2.4 8/6/2007

	Response.Buffer = true
'	if not session("webMasterAccess") then Response.Redirect("login.asp?task=logout")
'	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
	if not session("adminAccess") then Response.Redirect("login.asp")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "translator"
	pageMultiple = "translators"
	rCountText = "<!-!> on file."'	<!-!> is replaced on display
	frameName = "translators"
	tableWidth = 600
	colspan = 7
	
	pageTitle = "Translator Management"
	basePageTitle = "<a href='settings.asp' class='linkHeading'>Settings:</a>&nbsp;"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
'	+++++	Set up record count text
	if not isnull(session("translatorYear")) and session("translatorYear") <> "" and lcase(session("translatorYear")) <> "all" then
'		yearFilter = " AND (dateAdded >= #1/1/" & session("translatorYear") & "# AND dateAdded <= #12/31/" & session("translatorYear") & "#)"
		yearFilter = " AND (dateUpdated >= '" & session("translatorYear") & "-01-01' AND dateUpdated <= '" & session("translatorYear") & "-12-31')"
		yearFilterText = " from the year " & session("translatorYear")
		else
			yearFilterText = " from all years"
	end if

'	+++++	Determine search state
	select case Request.QueryString("search")
		case "yes"
			Session("searchField") = Request.Form("searchField") ' look for form fields first
			Session("searchText") = Request.Form("searchText") ' look for form fields first
			if Request.QueryString("searchField") <> "" then Session("searchField") = Request.QueryString("searchField")
			if Request.QueryString("searchText") <> "" then Session("searchText") = Request.QueryString("searchText")
		case "hold"
			Session("searchField") = Session("searchField")
			Session("searchText") = Session("searchText")
		case else
			Session("searchField") = ""
			Session("searchText") = ""
	end select
	
	session("searchText") = trim(replace(Session("searchText"),chr(34),""))' remove " from SQL statement
	
	if Session("searchText") <> "" and isNumeric(Session("searchText")) and Session("searchField") <> "year" then Session("searchField") = "ID"

'	+++++	Set up search criteria for SQL SELECT statement
	select case Session("searchField")
		case "fullName"
			if inStr(Session("searchText")," ") > 1 then
				firstName = left(Session("searchText"),inStr(Session("searchText")," ")-1)
				lastName = mid(Session("searchText"),inStr(Session("searchText")," ")+1)
				SQLsearch = " WHERE translatorAccess=1 and (firstName LIKE '%" & firstName & "%' AND lastName LIKE '%" & lastName & "%')"' AND activeRecord=true"
				else
					SQLsearch = " WHERE translatorAccess=1 and (firstName LIKE '%" & Session("searchText") & "%' OR lastName LIKE '%" & Session("searchText") & "%')"' AND activeRecord=true"
			end if
			rCountText = "<!-!> with '" & Session("searchText") & "' in the name on file."
			fullNameSearch = " selected"
			sortBy = "lastName"
			
		case "year"
			if isNumeric(Session("searchText")) then
				startDate = dateSerial(Session("searchText"),1,1)
				endDate = dateSerial(Session("searchText"),12,31)
				SQLsearch = " WHERE translatorAccess=1 and ( dateAdded BETWEEN '" & formatDate(startDate) & "' AND '" & formatDate(endDate) & "')"
				rCountText = "<!-!> added in the year " & Session("searchText") & " on file."
				else
					SQLsearch = " WHERE translatorAccess=1 and ID=0"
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
					SQLsearch = " WHERE translatorAccess=1 and ( dateAdded BETWEEN '" & formatDate(startDate) & "' AND '" & formatDate(endDate) & "')"
					rCountText = "<!-!> added in " & monthName(theMonth) & " of " & theYear & " on file."
					else
						badSearch = true
				end if
				else
					badSearch = true
			end if
			if badSearch then
				SQLsearch = " WHERE translatorAccess=1 and ID=0"
				rCountText = "Error searching for '" & Session("searchText") & "'.  Please enter a date in the format month/day/year."
			end if			
			monthYearSearch = " selected"
		
		case "inActiveRecord"
			SQLsearch = " WHERE translatorAccess=1 and users.activeRecord=0"
			rCountText = "<!-!> marked as in-active from all years on file."
			yearFilter = ""
			yearFilterText = " from all years"
			Session("searchText") = " " ' trick system to display results
			inActiveRecordSearch = " selected"
			
		case else
			SQLsearch = " WHERE translatorAccess=1 and ID > 0 AND activeRecord=1" & yearFilter ' show all accounts
			if session("webMasterAccess") then SQLsearch = " WHERE translatorAccess=1 and ID > 0" & yearFilter' show all accounts
			rCountText = "<!-!>" & yearFilterText & " on file."
			allRecords = true
	end select
	
	if not allRecords and Session("searchText") = "" then SQLsearch = " WHERE translatorAccess=1 and ID=0"
	if Session("searchText") = "" then
		SQLsearch = SQLsearch & " and users.activeRecord=1"
		pageMultiple="active " & pageMultiple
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
		case "dateAdded"
			orderBy = " ORDER BY dateAdded " & sortOrder
		case "firstName"
			orderBy = " ORDER BY firstName " & sortOrder & ", dateAdded DESC"
		case else
			orderBy = " ORDER BY dateAdded " & sortOrder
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
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel='stylesheet' href='../styles.css' type='text/css'>

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle1a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='60'><img src='../images/spacer.gif' width='60' height='1'></td><!-- dateAdded -->
    <td width="<%=tableWidth-400%>"><img src='../images/spacer.gif' width="<%=tableWidth-400%>" height='1'></td><!--accountUser  -->
	<td width='120'><img src='../images/spacer.gif' width='120' height='1'></td><!-- username -->
    <td width='120'><img src='../images/spacer.gif' width='120' height='1'></td><!-- password -->
    <td width='20'><img src='../images/spacer.gif' width='20' height='1'></td><!-- email -->
    <td width='60'><img src='../images/spacer.gif' width='60' height='1'></td><!-- adminAccessLink -->
    <td width='20'><img src='../images/spacer.gif' width='20' height='1'></td><!-- Delete column-->
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageIconHtml%></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfoNewHtml%><br>&nbsp;</td>
  </tr>
  
<form method='post' action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">

<%
	call displayMsg(msgText) ' ../ssi/functions_record_display
 
	SQL = "SELECT users.ID, users.activeRecord, users.dateAdded, users.userName, users.passWord, users.firstName, users.lastName, users.email, users.adminAccess, users.webMasterAccess FROM admin.users"
	SQL = SQL & SQLsearch & orderBy
'	Response.Write("<br>SQL=" & SQL )
	rCount = 0
	rsDB.CursorLocation = 3
	rsDB.Open SQL, adminConn, 1,1
	if not rsDB.BOF AND not rsDB.EOF then 'record(s) found
		rCount = rsDB.recordcount
'		++++++	Items per page display
		if rCount > session("recordsPerPage") then rsDB.Move(((pageNum-1) * session("recordsPerPage")))' position cursor
%>
		<tr class='tableHeading2'>
		  <td valign='bottom' align='center' height='18'><a href="javascript:sortColumn('dateAdded')" class='tableHeadingLink'>Date</td>
		  <td valign='bottom'>&nbsp;&nbsp;<a href="javascript:sortColumn('firstName')" class='tableHeadingLink'>Translator</a></td>
		  <td valign='bottom'>&nbsp;Username</td>
		  <td valign='bottom'>&nbsp;Password</td>
		  <td align='center' valign='bottom'>&nbsp;</td><!-- email -->
		  <td align='center' valign='bottom'>&nbsp;</td><!-- pass level -->
		  <td>&nbsp;</td>
		</tr>
<%		
		call hr()' ../ssi/functions_record_display

		rowFormat = "tableFont"
		Do While Not rsDB.EOF
			allowEdit = false
			ID = rsDB("ID")			
			dateAdded = setDate(rsDB("dateAdded")) ' ../ssi/functions_record_display
			
			adminAccess = rsDB("adminAccess")
			webMasterAccess = rsDB("webMasterAccess")
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			fullName = firstName & " " & lastName
			if fullName = " " then
				fullName = "No name on file"
				else
					if sortBy = "lastName" then fullName = lastName & ", " & firstName
			end if
			
			if len(fullName) > 20 then fullName = left(fullName,19) & ".."
			if not CBool(rsDB("activeRecord")) then fullName = "<strike>" & fullName & "</strike>"
			
			fullNameLink = fullName
			
			userName = "********"
			password = "********"
			
			if webMasterAccess and not session("webMasterAccess") then
				' don't display a webmaster account to a non-webmaster
				rCount = rCount - 1
				else' ok to list the account
			
					if session("adminID") = ID then allowEdit = true ' edit own account always
					if session("adminAccess") and not adminAccess then allowEdit = true ' allow an admin to edit all non-admin
					if session("webMasterAccess") then allowEdit = true ' web Master can edit all
					if allowEdit then
						fullNameLink = "<a href='" & frameName & "_edit.asp?ID=" & ID & "' class='tableLink'>" & fullName & "</a>"
'						userName = addSpace(rsDB("userName")) ' ../ssi/functions_record_display
'						password = addSpace(rsDB("password")) ' ../ssi/functions_record_display
					end if
			
					emailLink = addSpace(rsDB("email")) ' ../ssi/functions_record_display
					if emailLink <> "&nbsp;" then emailLink = "<a href='mailto:" & emailLink & "'><img src='../images/system/icon_envelope.gif' border='0' alt='Email " & firstName & " " & lastName & "'></a>"
			
					adminAccessLink = "Low level"
					if adminAccess then	adminAccessLink = "<font color='#990000'>High level</font>"
					if webMasterAccess then	adminAccessLink = "<font color='#009900'>Master</font>"
			
					delLink = "<a href='javascript:addDel(" & ID & ")' onMouseOver='delHov(" & ID & ")' onMouseOut='delOut(" & ID & ")'><img src='../images/system/icon_delete.gif' name='del" & ID & "' width='20' height='20' border='0' alt='Select this " & pageSingle & " to be deleted'></a>"
					if not session("adminAccess") then delLink = "&nbsp;"
					if not CBool(rsDB("activeRecord")) then delLink = "&nbsp;"
					if not allowEdit then delLink = "&nbsp;"
					
					
					Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
					Response.Write("<td align='right' height='22'>" & dateAdded & "</td>" & chr(10))
					Response.Write("<td>&nbsp;&nbsp;" & fullNameLink & "</td>" & chr(10))
					Response.Write("<td>&nbsp;" & userName & "</td>" & chr(10))
					Response.Write("<td>&nbsp;" & password & "</td>" & chr(10))
					Response.Write("<td align='center'>" & emailLink & "</td>" & chr(10))
					Response.Write("<td align='center'><small>" & adminAccessLink & "</small></td>" & chr(10))
					Response.Write("<td><input type='hidden' name='box" & ID & "' value='false'>" & delLink & "</td>" & chr(10))
					Response.Write("</tr>" & chr(10))
			
					if rowFormat = "tableFont" then
						rowFormat = "tableFont2"
						else
							rowFormat = "tableFont"
					end if
			
					itemCount = itemCount + 1
					if itemCount => session("recordsPerPage") then exit do
			end if
			rsDB.MoveNext
  		Loop
	end if
	rsDB.Close
	set rsDB = Nothing
%>

</table>
</center></div>

<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
<%
	colSpan = 1
	call showRecordCount(rCount,pageSingle,pageMultiple,rCountText,allRecords,frameName) ' ../ssi/functions_record_display.asp  6/11/2002
	
'	++++++	Items per page display
	if rCount > session("recordsPerPage") then
		call showPages(rCount,session("recordsPerPage"),pageNum,frameName) ' ../ssi/functions_record_display.asp
	end if
%>
  <tr>
	<td align='right'>&nbsp;<a href="javascript:deleteSelected();" onMouseOver="sendHov();" onMouseOut="sendOut();"><img src='../images/spacer.gif' name="delSelected" width="100" height="22" border='0'></a></td>
  </tr>
		
  </form>
  
  <tr>
	<td colspan='<%=colSpan%>'>
	  <form method='post' action='<%=frameName%>.asp?search=yes' id='searchForm' name='searchForm'>
	  <input type='hidden' name='sortBy' value='<%=sortBy%>'>
	  <input type='hidden' name='lowHigh' value='<%=lowHigh%>'>Search:&nbsp;
	    <select class='selectFieldFormat' name='searchField' onChange='document.searchForm.searchText.focus();'>
		  <option value='select'>- Select a field</option>
		  <option value='fullName' <%=fullNameSearch%>>Account name</option>
		  <option value='inActiveRecord' <%=inActiveRecordSearch%>>In-Active translators</option>
		  <option value='year' <%=yearSearch%>>Year added</option>
		  <option value='monthYear' <%=monthYearSearch%>>Month/year added</option>
		</select>&nbsp;for:&nbsp;<input class='searchTextFormat' name='searchText' size='12' value='<%=session("searchText")%>'>&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:document.searchForm.submit();' class='linkMed'>Do the search</a></form></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>