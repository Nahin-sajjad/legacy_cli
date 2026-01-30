<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->


<%	
'	+++++	Define page vars
	pageSingle = "shipping method"
	pageMultiple = "shipping methods"
	rCountText = "<!-!> on file."'	<!-!> is replaced on display
	frameName = "shipping"
	tableWidth = 600
	colSpan = 6
	
	pageTitle = "Shipping Method Management"
	basePageTitle = "<a href='settings.asp' class='linkHeading'>Settings:</a>&nbsp;"
		
'	+++++	Set up record count text
'	if lcase(session("shippingYear")) <> "all" then
'		yearFilter = " AND (dateAdded >= #1/1/" & session("shippingYear") & "# AND dateAdded <= #12/31/" & session("shippingYear") & "#)"
'		yearFilterText = " from the year " & session("shippingYear")
'		else
			yearFilterText = " from all years"
'	end if
	
'	+++++	Determine search state
	select case Request.QueryString("search")
		case "yes"
			Session("searchField") = Request.Form("searchField")' get form field
			Session("searchText") = Request.Form("searchText")' get form field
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

'	+++++	Set up search criteria for SQL SELECT statement
	select case Session("searchField")
		case "shipMethodID"
			SQLsearch = " WHERE shipMethodID LIKE ""%" & Session("searchText") & "%"""
			rCountText = "<!-!> with '" & Session("searchText") & "' in the shipping method ID number on file."
			shippingIDSearch = " selected"
		case "shipMethod"
			SQLsearch = " WHERE shipMethod LIKE ""%" & Session("searchText") & "%"""
			rCountText = "<!-!> with '" & Session("searchText") & "' in the shipping method name on file."
			shipMethodSearch = " selected"
			
		case "inActiveRecord"
			SQLsearch = " WHERE activeRecord=false" & yearFilter
			rCountText = "<!-!> set as in-active" & yearFilterText & " on file."
			inActiveRecordSearch = " selected"
			Session("searchText") = " "
		case "activeRecord"
			SQLsearch = " WHERE activeRecord=true" & yearFilter
			rCountText = "<!-!> set as active" & yearFilterText & " on file."
			activeRecordSearch = " selected"
			Session("searchText") = " "
			
		case "dateAdded"
			if isDate(Session("searchText")) then
				SQLsearch = " WHERE dateAdded='" & formatDate(Session("searchText")) & "'"
				rCountText = "<!-!> added '" & Session("searchText") & "' on file."
				else
					SQLsearch = " WHERE shipping.shipMethodID=0"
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
					SQLsearch = " WHERE shipping.shipMethodID=0"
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
				SQLsearch = " WHERE shipping.activeRecord = true"
				rCountText = "Error searching for '" & Session("searchText") & "'.  Enter a proper month/year as: 1/2001"
			end if			
			monthYearSearch = " selected"
		case else
			SQLsearch = " WHERE shipping.activeRecord = true" & yearFilter' show all
			rCountText = "<!-!>" & yearFilterText & " on file."
			allRecords = true
	end select
	
	if not allRecords and Session("searchText") = "" then SQLsearch = " WHERE shipMethodID=0"
	
'	+++++	Set up sort for SQL SELECT: ver 2.0 5/1/2005
'	+++++	SortBy may be set by search criteria for SQL SELECT statement setup
	if Request.QueryString("sortBy") <> "" then sortBy = Request.QueryString("sortBy")' check for a sort by re-direct
	if Request.form("sortBy") <> "" then sortBy = Request.form("sortBy") ' check to see if submited thru searchForm first

	lowHigh = Request.form("lowHigh")
	if lowHigh = "" then lowHigh = Request.QueryString("lowHigh")' check for a sort by re-direct
	if lowHigh = "" then lowHigh = "true"
	select case lowHigh
		case "true"
			sortOrder = "ASC"
		case "false"
			sortOrder = "DESC"
	end select
	
	select case sortBy
		case "ID"
			orderBy = " ORDER BY shipping.shipMethodID " & sortOrder
		case "dateAdded"
			orderBy = " ORDER BY dateAdded " & sortOrder & ", shipping.shipMethodID " & sortOrder
		case "shipOrder"
			orderBy = " ORDER BY shipOrder " & sortOrder
		case "shipMethod"
			orderBy = " ORDER BY shipMethod " & sortOrder
		case "shippingBaseRate"
			orderBy = " ORDER BY shippingBaseRate " & sortOrder
		case "displayMethod"
			orderBy = " ORDER BY displayMethod " & sortOrder
		case else
			orderBy = " ORDER BY shipOrder ASC"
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

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width="60"><img src='../images/spacer.gif' width="60" height='1'></td><!--dateAdded  -->
    <td width="50"><img src='../images/spacer.gif' width="50" height='1'></td><!--shipOrder  -->
    <td width="<%=tableWidth-300%>"><img src='../images/spacer.gif' width="<%=tableWidth-300%>" height='1'></td><!--shipMethod  -->
	<td width="150"><img src='../images/spacer.gif' width="150" height='1'></td><!-- shippingBaseRate -->
    <td width="20"><img src='../images/spacer.gif' width="20" height='1'></td><!--displayMethod  -->
    <td width="20"><img src='../images/spacer.gif' width="20" height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right' valign='bottom'><%=pageIconHtml%></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfoNewHtml%><br>&nbsp;</td>
  </tr>

<form method="post" action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">

<%
  	call displayMsg(msgText) ' ../ssi/functions_record_display.asp
  
	set rsDB = Server.CreateObject("ADODB.Recordset")	
	SQL = "SELECT shipping.shipMethodID, shipping.activeRecord, shipping.dateAdded, shipping.shipOrder, shipping.shipMethod, shipping.colorCode, shipping.shippingBaseRate, shipping.displayMethod FROM shipping"
	SQL = SQL & SQLsearch & orderBy
'	Response.Write("SQL=" & SQL )
	rCount = 0
	rsDB.CursorLocation = 3
	rsDB.Open SQL, recordsConn, 1,1
	if not rsDB.BOF AND not rsDB.EOF then 'record(s) found
		rCount = rsDB.recordcount
'		++++++	Items per page display
		if rCount > session("recordsPerPage") then rsDB.Move(((pageNum-1) * session("recordsPerPage")))' position cursor
%>
		<tr class='tableHeading2'>
		  <td align="center" valign="bottom" height='18'><a href="javascript:sortColumn('dateAdded')" class="tableHeadingLink">Date</a></td>
		  <td align="left" valign="bottom">&nbsp;<a href="javascript:sortColumn('shipOrder')" class="tableHeadingLink">Order</a></td>
		  <td align="left" valign="bottom">&nbsp;<a href="javascript:sortColumn('shipMethod')" class="tableHeadingLink">Shipping method</a></td>
		  <td align="left" valign="bottom">&nbsp;<a href="javascript:sortColumn('shippingBaseRate')" class="tableHeadingLink"><%if application("shippingSystem") = "weight" or application("shippingSystem") = "perItem" then Response.Write("Base rate")%></a></td>
		  <td align="left" valign="bottom"><a href="javascript:sortColumn('displayMethod')" class="tableHeadingLink"><img src='../images/system/icon_active.gif' width='18' height='18' border='0'></a></td>
		  <td>&nbsp;<!--helpIcon--></td>
		</tr>
<%
		call (hr) ' functions_record_display
		
		shippingBaseRate = "&nbsp;"
		rowFormat = "tableFont"
		Do While Not rsDB.EOF
			ID = rsDB("shipMethodID")
			dateAdded = setDate(rsDB("dateAdded"))' ../ssi/functions_products.asp
			shipOrder = rsDB("shipOrder")
			
			if application("shippingSystem") = "weight" or application("shippingSystem") = "perItem" then shippingBaseRate = currencyTest(rsDB("shippingBaseRate"))
			
			shipMethod = rsDB("shipMethod")
			if isNull(shipMethod) or shipMethod = "" then shipMethod = "No name on file"
			if len(shipMethod) > 27 then shipMethod = left(shipMethod,27) & ".."
			
			if not CBool(rsDB("activeRecord")) then shipMethod = "<strike>" & shipMethod & "</strike>"
			
			colorCode = rsDB("colorCode")
			if not isNull(colorCode) then shipMethod = "<font color='#" & colorCode & "'>" & shipMethod & "</font>"
			
			shipMethodLink = "&nbsp;<a href='" & frameName & "_edit.asp?ID=" & ID & "' class='tableLink'>" & shipMethod & "</a>"
			
			displayMethodLink = "&nbsp;"
			if rsDB("displayMethod") then displayMethodLink = "<img src='../images/system/icon_check.gif' width='18' height='18'>"
			
			delLink = "<a href='javascript:addDel(" & ID & ")' onMouseOver='delHov(" & ID & ")' onMouseOut='delOut(" & ID & ")'><img src='../images/system/icon_delete.gif' name='del" & ID & "' width='20' height='20' border='0' alt='Select this " & pageSingle & " to be deleted'></a>"
			if not session("adminAccess") then delLink = "&nbsp;"
			if not CBool(rsDB("activeRecord")) then delLink = "&nbsp;"
				
			Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
			Response.Write("<td align='right' height='22'>" & dateAdded & "&nbsp;</td>" & chr(10))
			Response.Write("<td align='center'>&nbsp;" & shipOrder & "</td>" & chr(10))
			Response.Write("<td>" & shipMethodLink & "</td>" & chr(10))
			Response.Write("<td>" & shippingBaseRate & "</td>" & chr(10))
			Response.Write("<td>" & displayMethodLink & "</td>" & chr(10))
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
	call (hr) ' functions_record_display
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
		call showPages(rCount,session("recordsPerPage"),pageNum,frameName)  ' ../ssi/functions_record_display.asp
	end if
%>
  <tr>
	<td align='right'>&nbsp;<a href="javascript:deleteSelected();" onMouseOver="sendHov();" onMouseOut="sendOut();"><img src='../images/spacer.gif' name="delSelected" width="100" height="22" border='0'></a></td>
  </tr>
		
  </form>
		
  <tr>
	<td>
	  <form method='post' action='<%=frameName%>.asp?search=yes' id='searchForm' name='searchForm'>
	  <input type='hidden' name='sortBy' value='<%=sortBy%>'>
	  <input type='hidden' name='lowHigh' value='<%=lowHigh%>'>Search:&nbsp;
	    <select class='selectFieldFormat' name='searchField' onChange='document.searchForm.searchText.focus();'>
		  <option value='select'>- Select a field</option>
		  <option value="shippingID" <%=shipMethodIDSearch%>>Shipping method ID#</option>
		  <option value="shipMethod" <%=shipMethodSearch%>>Shipping method name</option>
		  <option value='activeRecord' <%=activeRecordSearch%>>Active shipping methods</option>
		  <option value='inActiveRecord' <%=inActiveRecordSearch%>>In-Active shipping methods</option>
		  <option value="dateAdded" <%=dateAddedSearch%>>Date shipping method added</option>
		  <option value="year" <%=yearSearch%>>Year shipping method added</option>
		  <option value="monthYear" <%=monthYearSearch%>>Month/year shipping method added</option>
		</select>&nbsp;for:&nbsp;<input class='searchTextFormat' name='searchText' size='12' value='<%=session("searchText")%>'>&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:document.searchForm.submit();' class='linkMed'>Do the search</a></form></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>