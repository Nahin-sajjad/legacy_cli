<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("../login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->


<%
'	+++++	Define page vars
	pageSingle = "upgrade history entry"
	pageMultiple = "upgrade history entries"
	rCountText = "<!-!> on file."'	<!-!> is replaced on display
	frameName = "history"
	tableWidth = 600
	colSpan = 5
	
	pageTitle = "Upgrade History"
	basePageTitle = "<a href='menu_kb.asp' class='linkHeading'>Knowledge Base:</a>&nbsp;"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
'	+++++	Set up record count text
'	if lcase(session("administratorYear")) <> "all" then
'		yearFilter = " AND (dateAdded >= #1/1/" & session("administratorYear") & "# AND dateAdded <= #12/31/" & session("administratorYear") & "#)"
'		yearFilter = " AND (dateUpdated >= #1/1/" & session("administratorYear") & "# AND dateUpdated <= #12/31/" & session("administratorYear") & "#)"
'		yearFilterText = " from the year " & session("administratorYear")
'		else
			yearFilterText = " from all years"
'	end if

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
		case "historyID"
			SQLsearch = " WHERE history.ID LIKE ""%" & Session("searchText") & "%"""
			rCountText = "<!-!> with '" & Session("searchText") & "' as an entry ID number on file."
			historyIDSearch = " selected"
			
		case "title"
			SQLsearch = " WHERE title LIKE ""%" & Session("searchText") & "%"""
			rCountText = "<!-!> with '" & Session("searchText") & "' in the title on file."
			titleSearch = " selected"
			
		case "author"
			SQLsearch = " WHERE author LIKE ""%" & Session("searchText") & "%""'"
			rCountText = "<!-!> with '" & Session("searchText") & "' as an author on file."
			authorSearch = " selected"
		
		case "dateAdded"
			if isDate(Session("searchText")) then
				SQLsearch = " WHERE dateAdded='" & formatDate(Session("searchText")) & "'"
				rCountText = "<!-!> added '" & Session("searchText") & "' on file."
				else
					SQLsearch = " WHERE history.ID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Please enter a proper date in the format month/day/year."
			end if	
			dateAddedSearch = " selected"
			
		case "year"
			if isNumeric(Session("searchText")) then
				startDate = dateSerial(Session("searchText"),1,1)
				endDate = dateSerial(Session("searchText"),12,31)
				SQLsearch = " WHERE ( dateAdded BETWEEN '" & formatDate(startDate) & "' AND '" & formatDate(endDate) & "')"
				rCountText = "<!-!> added in the year " & Session("searchText") & " on file."
				else
					SQLsearch = " WHERE history.ID=0"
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
					SQLsearch = " WHERE ( dateAdded BETWEEN '" & formatDate(startDate) & "' AND '" & formatDate(endDate) & "')"
					rCountText = "<!-!> added in " & monthName(theMonth) & " of " & theYear & " on file."
					else
						badSearch = true
				end if
				else
					badSearch = true
			end if
			if badSearch then
				SQLsearch = " WHERE history.ID=0"
				rCountText = "Error searching for '" & Session("searchText") & "'.  Enter a proper month/year as 1/2001"
			end if			
			monthYearSearch = " selected"
		
		case "inActiveRecord"
			SQLsearch = " WHERE activeRecord=0"
			rCountText = "<!-!> marked as in-active from all years on file."
			yearFilter = ""
			yearFilterText = " from all years"
			Session("searchText") = " " ' trick system to display results
			inActiveRecordSearch = " selected"
			
		case else
			SQLsearch = " WHERE ID > 0 AND activeRecord=1" & yearFilter ' show all accounts
			if session("webMasterAccess") then SQLsearch = " WHERE ID > 0" & yearFilter' show all accounts
			rCountText = "<!-!>" & yearFilterText & " on file."
			allRecords = true
		'	SQLsearch = " WHERE history.ID > 0" & yearFilter' show all
	end select
	
	if not allRecords and Session("searchText") = "" then SQLsearch = " WHERE ID=0"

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
			orderBy = " ORDER BY dateAdded " & sortOrder & ", history.ID " & sortOrder
		case "title"
			orderBy = " ORDER BY title " & sortOrder
		case "author"
			orderBy = " ORDER BY author " & sortOrder & ", dateAdded DESC"
		case else
			orderBy = " ORDER BY dateAdded DESC"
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

<body leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle1a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width="60"><img src="../images/spacer.gif" width="60" height="1"></td><!-- dateAdded  -->
    <td width="50"><img src="../images/spacer.gif" width="50" height="1"></td><!-- author  -->
    <td width="<%=tableWidth-200%>"><img src="../images/spacer.gif" width="<%=tableWidth-200%>" height="1"></td><!-- title -->
    <td width="60"><img src="../images/spacer.gif" width="60" height="1"></td><!-- edit  -->
    <td width="30"><img src="../images/spacer.gif" width="30" height="1"></td><!-- delete  -->
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageIconHtml%></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfoNewHtml%><br>&nbsp;</td>
  </tr>

<form method="post" action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">

<%
  	call displayMsg(msgText) ' ../ssi/functions_record_display	
  
	SQL = "SELECT history.ID, history.dateAdded, history.title, history.author, history.activeRecord FROM log.history"
	SQL = SQL & SQLsearch & orderBy
'	Response.Write("<br>SQL=" & SQL )
	rCount = 0
	rsDB.CursorLocation = 3
	rsDB.Open SQL, logConn, 1,1
	if not rsDB.BOF AND not rsDB.EOF then 'record(s) found
		rCount = rsDB.recordcount
'		++++++	Items per page display
		if rCount > session("recordsPerPage") then rsDB.Move(((pageNum-1) * session("recordsPerPage")))' position cursor
%>
		<tr class='tableHeading2'>
		  <td align="center" valign="bottom" height='18'><a href="javascript:sortColumn('dateAdded')" class="tableHeadingLink">Date</a></td>
		  <td align="left" valign="bottom">&nbsp;<a href="javascript:sortColumn('author')" class="tableHeadingLink">Author</a></td>
		  <td align="left" valign="bottom">&nbsp;<a href="javascript:sortColumn('title')" class="tableHeadingLink">Title</a></td>
		  <td>&nbsp;</td>
		  <td>&nbsp;</td>
		</tr>
<%
		call hr() ' functions_records_display
		
		rowFormat = "tableFont"
		Do While Not rsDB.EOF
			ID = rsDB("ID")
			'dateAdded = setDate(rsDB("dateAdded")) ' ../ssi/functions_record_display
			dateAdded = FormatDateTime(rsDB("dateAdded"),vbShortDate)
			
			author = rsDB("author")
			if not isNull(author) then
				author = left(author,1)' & "."
				if inStr(rsDB("author")," ") > 1 then ' space found - put together initials
					author = author & mid(rsDB("author"),inStr(rsDB("author")," ")+1,1)' & "."
				end if
				else
					author = "No name on file"
			end if
			
			if len(author) > 38 then author = left(author,37) & ".."
			if not CBool(rsDB("activeRecord")) then author = "<strike>" & author & "</strike>"
			
			authorLink = "<a href=""javascript:openPopupWindow('history_display.asp?ID=" & ID & "',400,640);"" class='tableLink'>" & author & "</a>"

			title = rsDB("title")
			if len(title) > 75 then title = left(title,74) & ".."
			if not CBool(rsDB("activeRecord")) then title = "<strike>" & title & "</strike>"
			titleLink = "<a href=""javascript:openPopupWindow('history_display.asp?ID=" & ID & "',400,640);"" class='tableLink'>" & title & "</a>"
			
			editLink = "<a href='" & frameName & "_edit.asp?ID=" & ID & "' class='tableLink'>Edit entry</a>"
				
			delLink = "<a href='javascript:addDel(" & ID & ")' onMouseOver='delHov(" & ID & ")' onMouseOut='delOut(" & ID & ")'><img src='../images/system/icon_delete.gif' name='del" & ID & "' width='20' height='20' border='0' alt='Select this " & pageSingle & " to be deleted'></a>"
			if not session("adminAccess") then delLink = "&nbsp;"
			delLink = "&nbsp;"
					
			Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
			Response.Write("<td align='right' height='20'>" & dateAdded & "</td>" & chr(10))
			Response.Write("<td>&nbsp;&nbsp;" & authorLink & "</td>" & chr(10))
			Response.Write("<td>&nbsp;" & titleLink & "</td>" & chr(10))
			Response.Write("<td>&nbsp;" & editLink & "</td>" & chr(10))
			Response.Write("<td><input type='hidden' name='box" & ID & "' value='false'>" & delLink & "</td>" & chr(10))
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
		  <option value="historyID" <%=historyIDSearch%>>Entry ID#</option>
		  <option value="title" <%=titleSearch%>>Title</option>
		  <option value="author" <%=authorSearch%>>Author</option>
		  <option value='inActiveRecord' <%=inActiveRecordSearch%>>In-Active <%=pageSingle%></option>
		  <option value="dateAdded" <%=dateAddedSearch%>>Date entry added</option>
		  <option value="year" <%=yearSearch%>>Year entry added</option>
		  <option value="monthYear" <%=monthYearSearch%>>Month/year entry added</option>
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
