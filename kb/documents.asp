<%
'	Ver 3.0 9/20/2006, 1/2/2007, 2/28/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 3.1  8/8/2007

'	The document system uses the docTypeID field to assign a single selected document type

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("../admin/login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("../admin/login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "ASI document"
	pageMultiple = "ASI documents"
	rCountText = "<!-!> on file."'	<!-!> is replaced on display
	frameName = "documents" ' update in jScript function detailsOpen() also
	tableWidth = 600
	colSpan = 7

	pageTitle = "Documents"
	basePageTitle = "<a href='menu_kb.asp' class='linkHeading'>Knowledge Base:</a>&nbsp;"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
'	Create an array from the docTypes db table info	
	Set cnDB = Server.CreateObject("ADODB.Connection")
	cnDB.Open recordsConn
	Set rstGetRows = cnDB.Execute("SELECT docTypes.docTypeID, docTypes.docTypeName, docTypes.colorCode FROM records.docTypes ORDER BY docTypeID ASC")
	if not rstGetRows.bof and not rstGetRows.eof then
		docTypes = rstGetRows.GetRows() ' make array (2,x) 0=ID, 1=Name, 2=Color
		rstGetRows.Close
		else
			dim docTypes(2,0)
	end if
	Set rstGetRows = Nothing
	cnDB.Close
	Set cnDB = Nothing
	docTypeCount = UBound(docTypes, 2) + 1 ' add 1 to compensate for starting at 0
	
'	+++++	Set up record count text
	if lcase(session("documentYear")) <> "all" then
	'	yearFilter = " AND (dateAdded >= #1/1/" & session("documentYear") & "# AND dateAdded <= #12/31/" & session("documentYear") & "#)"
		yearFilter = " AND (dateUpdated >= '" & session("documentYear") & "-01-01' AND dateUpdated <= '" & session("documentYear") & "-12-31')"
		yearFilterText = " from the year " & session("documentYear")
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
	
	session("searchText") = trim(replace(Session("searchText"),chr(34),""))' remove " from SQL statement

	if Session("searchText") <> "" and isNumeric(Session("searchText")) and Session("searchField") <> "year" and Session("searchField") <> "docFileName" then Session("searchField") = "documentsID"

'	+++++	Set up search criteria for SQL SELECT statement
	select case Session("searchField")
		case "documentsID"
			if not isNumeric(Session("searchText")) or Session("searchText") = "" then Session("searchText") = 0
			SQLsearch = " WHERE documents.ID=" & Session("searchText")
			rCountText = "<!-!> with '" & Session("searchText") & "' in the document ID number on file."
			documentsIDSearch = " selected"

		case "docName"
			SQLsearch = " WHERE (docName LIKE ""%" & Session("searchText") & "%"" OR docDesc LIKE ""%" & Session("searchText") & "%"" OR docFileName LIKE ""%" & Session("searchText") & "%"")"
			rCountText = "<!-!> with '" & Session("searchText") & "' in the name or description on file."
			docNameSearch = " selected"

		case "docFileName"
			SQLsearch = " WHERE (docFileName LIKE ""%" & Session("searchText") & "%"")"
			rCountText = "<!-!> with '" & Session("searchText") & "' in the file name on file."
			docFileNameSearch = " selected"
			
		case "dateAdded"
			if isDate(Session("searchText")) then
				SQLsearch = " WHERE dateAdded='" & formatDate(Session("searchText")) & "'"
				rCountText = "<!-!> added '" & Session("searchText") & "' on file."
				else
					SQLsearch = " WHERE documents.ID=0"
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
					SQLsearch = " WHERE documents.ID=0"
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
				SQLsearch = " WHERE documents.ID=0"
				rCountText = "Error searching for '" & Session("searchText") & "'.  Enter a proper month/year as: 1/2001"
			end if			
			monthYearSearch = " selected"
			
		case "activeRecord"
			SQLsearch = " WHERE activeRecord=true" & yearFilter
			rCountText = "<!-!> set as active" & yearFilterText & " on file."
			yearFilter = ""
			yearFilterText = " from all years"
			Session("searchText") = " " ' trick system to display results
			activeRecordSearch = " selected"
			
		case "inActiveRecord"
			SQLsearch = " WHERE activeRecord=false" & yearFilter
			rCountText = "<!-!> set as in-active" & yearFilterText & " on file."
			yearFilter = ""
			yearFilterText = " from all years"
			Session("searchText") = " " ' trick system to display results
			inActiveRecordSearch = " selected"
			
		case else
			SQLsearch = " WHERE documents.ID > 0" & yearFilter' show all
			rCountText = "<!-!>" & yearFilterText & " on file."
			allRecords = true
	end select

	if not allRecords and Session("searchText") = "" then SQLsearch = " WHERE documents.ID=0"
	
'	+++++	Set up filter 5/10/6, 8/8/7
	if Request.QueryString("docTypeID") <> "" and isNumeric(Request.QueryString("docTypeID")) then  session("searchFilter") = cInt(Request.QueryString("docTypeID"))
'	Response.Write("<br>searchFilter=" & Request.form("searchFilter") )
	if isNumeric(session("searchFilter")) and session("searchFilter") <> "" and session("searchFilter") <> "0" then ' apply the filter
		filterTypeID = -1
		for c = 0 to docTypeCount-1
			if docTypes(0,c) = cInt(session("searchFilter")) then filterTypeID = c ' position in array
		next
		
		if cInt(session("searchFilter")) =< docTypeCount then ' 1/2/7
			SQLfilter = " AND docTypeID=" & docTypes(0,filterTypeID)
			filterText = "<br>Only <b>'" & docTypes(1,filterTypeID) & "'</b> documents are being displayed."
			searchFilterText = "&nbsp;&nbsp;<b>" & docTypes(1,filterTypeID) & "</b>"
			allRecords = false
		end if
		
		else ' set default - display all
			SQLfilter = ""' AND docTypeID > 0"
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
			orderBy = " ORDER BY documents.ID " & sortOrder
		case "dateAdded"
			orderBy = " ORDER BY dateAdded " & sortOrder & ", documents.ID " & sortOrder
		case "docName"
			orderBy = " ORDER BY docName " & sortOrder
		case "docTypeID"
			orderBy = " ORDER BY docTypeID " & sortOrder
		case else
			orderBy = " ORDER BY docName ASC"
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
			msgText = delText & " been deleted <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "5"
			msgText = "The information for this new " & pageSingle & " has been added to the database<br>and the " & pageSingle & " has been uploaded <font color='#009900'>successfully.<br>&nbsp;</font>"
		case "6"
			msgText = "The " & pageMultiple & " record has been updated, the old " & pageSingle & "<br>on the web server deleted, and the new " & pageSingle & " uploaded <font color='#009900'>successfully.<br>&nbsp;</font>"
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
    <td width="60"><img src='../images/spacer.gif' width="60" height="1"></td><!--dateAdded  -->
    <td width='<%=tableWidth-390%>'><img src='../images/spacer.gif' width='<%=tableWidth-390%>' height='1'></td><!--docName  -->
    <td width='80'><img src='../images/spacer.gif' width='80' height='1'></td><!-- spacer  -->
    <td width="100"><img src='../images/spacer.gif' width="100" height="1"></td><!-- docTypeID -->
    <td width="100"><img src='../images/spacer.gif' width="100" height="1"></td><!-- view document -->
    <td width="30"><img src='../images/spacer.gif' width="30" height="1"></td><!-- fileType -->
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td><!-- delete -->
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle & searchFilterText%></td>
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
	<td colspan='3'><%=pageInfoNewHtml%></td>
	<td colspan='<%=colSpan-3%>' align='right' width='280'>Filter by:&nbsp;<%
	
	Response.Write("<select class='selectFieldFormat' name='searchFilter' onChange='document.filterForm.submit();'>" & chr(10))
	Response.Write("<option value=''>- Select a document type</option>" & chr(10))

	for c = 0 to docTypeCount-1
		Response.Write("<option value='" & docTypes(0,c) & "'")
		if cStr(Session("searchFilter")) = cStr(docTypes(0,c)) then Response.Write(" selected")
		Response.Write(">" & docTypes(1,c) & " documents</option>" & chr(10))
	next
	
	Response.Write("<option value=''>- Show all document types</option>" & chr(10))
	Response.Write("</select>&nbsp;")
	%></td>
  </tr>
</form>

  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
<form method='post' action='<%=frameName%>_update.asp?task=remove' id='deleteForm' name='deleteForm'>

<%	
  	call displayMsg(msgText) ' ../ssi/functions_record_display
  
	SQL = "SELECT documents.ID, documents.activeRecord, documents.dateAdded, documents.featuredRecord, documents.docTypeID, documents.docName, documents.docFileName, documents.activeRecord FROM records.documents"
	SQL = SQL & SQLsearch & SQLfilter & orderBy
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
		  <td align="center" valign="bottom"><a href="javascript:sortColumn('dateAdded')" class="tableHeadingLink">Date</a></td>
		  <td align="left" valign="bottom" colspan='2'>&nbsp;<a href="javascript:sortColumn('docName')" class="tableHeadingLink">Document name</a></td>
		  <td align="left" valign="bottom"><a href="javascript:sortColumn('docTypeID')" class="tableHeadingLink">Type</a></td>
		  <td align="left" valign="bottom">&nbsp;</td><!-- view doc -->
		  <td align="center" valign="bottom"><img src='../images/system/icon_preview.gif' width='18' height='18' border='0'>&nbsp;&nbsp;</td>
		  <td>&nbsp;</td><!--helpIcon-->
		</tr>
<%
		call hr()' ../ssi/functions_record_display.asp
		
		rowFormat = "tableFont"
		Do While Not rsDB.EOF
			ID = rsDB("ID")
			dateAdded = setDate(rsDB("dateAdded")) ' ../ssi/functions_record_display
			
			docName = rsDB("docName")
			docFileName = rsDB("docFileName")
			if isNull(docFileName) then docFileName = ""
				
			if len(docName) > 66 then docName = left(docName,65) & ".."
			if rsDB("featuredRecord") then docName = "<font color='#009900'>" & docName & "</font>"
			if not(CBool(rsDB("activeRecord"))) then docName = "<strike>" & docName & "</strike>"
			docNameLink = "&nbsp;<a href='" & frameName & "_edit.asp?ID=" & ID & "' class='tableLink'>" & docName & "</a>"
'			docNameLink = "&nbsp;<a href=""javascript:openPopupWindow('../" & application("documentsFolder") & "/" & frameName & "_display_details.asp?searchText=" & ID & "&msgCode=" & right(docFileName,3) & "',420,560);"" class='tableLink'>" & docName & "</a>"
		
			docTypeID = rsDB("docTypeID")
			if isNull(docTypeID) or docTypeID = "" or docTypeID > docTypeCount then docTypeID = 0
			docTypeHtml = docTypes(1,docTypeID-1)
			if not(CBool(rsDB("activeRecord"))) then docTypeHtml = "<strike>" & docTypeHtml & "</strike>"
			docTypeHtml = "<font color='#" & docTypes(2,docTypeID-1) & "'>" & docTypeHtml & "</font>"
			docTypeLink = "<a href='" & frameName & ".asp?search=yes&searchFilter=" & docTypeID & "' class='tableLink'>" & docTypeHtml & "</a>"
	
			docPreviewLink = "&nbsp;<a href=""javascript:openPopupWindow('../" & application("documentsFolder") & "/" & frameName & "_display_details.asp?searchText=" & ID & "&msgCode=" & right(docFileName,3) & "',420,560);"" class='tableLink'>View document</a>"
'			docPreviewLink = "&nbsp;<a href='" & frameName & "_edit.asp?ID=" & ID & "' class='tableLink'>Edit document</a>"
					
			fileIconLink = "&nbsp;"
			if not isNull(rsDB("docFileName")) then
				fileIconLink = "<a href=""javascript:openPopupWindow('../" & application("documentsFolder") & "/" & frameName & "_display_details.asp?searchText=" & ID & "&msgCode=" & right(docFileName,3) & "',420,560);""><img src='../images/system/icon_doctype_" & mid(rsDB("docFileName"),1+inStrRev(rsDB("docFileName"),".")) & ".gif' width='20' height='20' border='0'></a>"		
			end if
			
			delLink = "<a href='javascript:addDel(" & ID & ")' onMouseOver='delHov(" & ID & ")' onMouseOut='delOut(" & ID & ")'><img src='../images/system/icon_delete.gif' name='del" & ID & "' width='20' height='20' border='0' alt='Select this " & pageSingle & " to be deleted'></a>"
			if not session("adminAccess") then delLink = "&nbsp;"
			if not CBool(rsDB("activeRecord")) then delLink = "&nbsp;"
			
			Response.Write("  <tr class='" & rowFormat & "'>" & chr(10))
			Response.Write("    <td align='right'>" & dateAdded & "&nbsp;</td>" & chr(10))
			Response.Write("    <td colspan='2'>" & docNameLink & "</td>" & chr(10))
			Response.Write("    <td>" & docTypeLink & "</td>" & chr(10))
			Response.Write("    <td>" & docPreviewLink & "</td>" & chr(10))
			Response.Write("    <td>" & fileIconLink & "</td>" & chr(10))
			Response.Write("    <td><input type='hidden' name='box" & ID & "' value='false'>" & delLink & "</td>" & chr(10))
			Response.Write("  </tr>" & chr(10))
			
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
'	call (hr) ' functions_record_display
%>

</table>
</center></div>

<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
<%
	colSpan = 1
	call showRecordCount(rCount,pageSingle,pageMultiple,rCountText & filterText,allRecords,frameName)' ../ssi/functions_record_display  6/11/2002
	
'	++++++	Items per page display
	if rCount > session("recordsPerPage") then
		call showPages(rCount,session("recordsPerPage"),pageNum,frameName) ' ../ssi/functions_record_display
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
		  <option value="documentsID" <%=documentsIDSearch%>>Document ID#</option>
		  <option value="docName" <%=docNameSearch%>>Document name / description</option>
		  <option value="docFileName" <%=docFileNameSearch%>>Document file name</option>
		  <option value='activeRecord' <%=activeRecordSearch%>>Active documents</option>
		  <option value='inActiveRecord' <%=inActiveRecordSearch%>>In-Active documents</option>
		  <option value="dateAdded" <%=dateAddedSearch%>>Date document added</option>
		  <option value="year" <%=yearSearch%>>Year document added</option>
		  <option value="monthYear" <%=monthYearSearch%>>Month/year document added</option>
		</select>&nbsp;for:&nbsp;<input class='searchTextFormat' name='searchText' size='12' value='<%=session("searchText")%>'>&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:document.searchForm.submit();' class='linkMed'>Do the search</a></td>
  </tr>
  <tr>
	<td></td>
  </tr>
  <tr>
	<td>&nbsp;Filter by:&nbsp;&nbsp;&nbsp;<%
	
	Response.Write("<select class='selectFieldFormat' name='searchFilter' onChange='document.searchForm.submit();'>" & chr(10))
	Response.Write("<option value=''>- Select a document type</option>" & chr(10))

	for c = 0 to docTypeCount-1
		Response.Write("<option value='" & docTypes(0,c) & "'")
		if cStr(Session("searchFilter")) = cStr(docTypes(0,c) ) then Response.Write(" selected")
		Response.Write(">" & docTypes(1,c) & " documents</option>" & chr(10))
	next
	
	Response.Write("<option value=''>- Show all document types</option>" & chr(10))
	Response.Write("</select>&nbsp;")
	%></td>
  </tr>
  </form>
<%		if session("adminAccess") then %>
		  <tr>
			<td><a class="linkMed" href="javascript:openPopupWindow('../admin/popup_table_display.asp?tableName=docTypes',500,300);"><img src="../images/system/icon_system_docTypes_edit.gif" width="18" height="18" border="0" alt="Modify document types">&nbsp;Modify document types</a></td>
		  </tr>
<%		end if	%>
  <tr>
	<td><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>	
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
