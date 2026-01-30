<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "category"
	pageMultiple = "categories"
	rCountText = "<!-!> on file."'	<!-!> is replaced on display
	frameName = "category"
	tableWidth = 600
	colSpan = 5
	
	pageTitle = "Category Management"
	basePageTitle = "<a href='products.asp' class='linkHeading'>Products:</a>&nbsp;"
		
'	+++++	Set up record count text
'	if lcase(session("categoryYear")) <> "all" then
'		yearFilter = " AND (dateAdded >= #1/1/" & session("categoryYear") & "# AND dateAdded <= #12/31/" & session("categoryYear") & "#)"
'		yearFilterText = " from the year " & session("categoryYear")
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
		case "catID"
			SQLsearch = " WHERE catID LIKE ""%" & Session("searchText") & "%"""
			rCountText = "<!-!> with '" & Session("searchText") & "' in the category ID number on file."
			shippingIDSearch = " selected"
		case "categoryName"
			SQLsearch = " WHERE categoryName LIKE ""%" & Session("searchText") & "%"""
			rCountText = "<!-!> with '" & Session("searchText") & "' in the category name on file."
			categoryNameSearch = " selected"
			sortBy = "categoryName"
			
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
			
		case else
			SQLsearch = " WHERE catID > 0" & yearFilter' show all
			rCountText = " <!-!>" & yearFilterText & " on file."
			allRecords = true
	end select

	if not allRecords and Session("searchText") = "" then SQLsearch = " WHERE ID=0"
		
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
		case "catID"
			orderBy = " ORDER BY catID " & sortOrder
		case "categoryName"
			orderBy = " ORDER BY categoryName " & sortOrder & ", catID " & sortOrder
		case else
			orderBy = " ORDER BY categoryName, catID DESC"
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
<table class='tableStyle2a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='10'><img src='../images/spacer.gif' width='10' height='1'></td><!-- spacer -->
    <td width='<%=tableWidth-90%>'><img src='../images/spacer.gif' width='<%=tableWidth-90%>' height='1'></td></td><!--departmentName  -->
    <td width='40'><img src='../images/spacer.gif' width='40' height='1'></td><!-- ID -->
	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td><!-- delete -->
    <td width='20'><img src='../images/spacer.gif' width='20' height='1'></td><!-- preview -->
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right' valign='bottom'><%=pageIconHtml%></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfoNewHtml%><br>&nbsp;</td>
  </tr>

<form method='post' action='<%=frameName%>_update.asp?task=remove' id='deleteForm' name='deleteForm'>

<%
  	call displayMsg(msgText)' ../ssi/functions_record_display
  
	set rsDB = Server.CreateObject("ADODB.Recordset")	
	SQL = "SELECT category.activeRecord, category.catID, category.categoryName, category.keywords, category.[desc] FROM products.category"
	SQL = SQL & SQLsearch & orderBy
'	Response.Write("SQL=" & SQL )
	rCount = 0
	rsDB.CursorLocation = 3
	rsDB.Open SQL, productsConn, 1,1
	if not rsDB.BOF AND not rsDB.EOF then 'record(s) found
		rCount = rsDB.recordcount
'		++++++	items per page display
		if rCount > session("recordsPerPage") then rsDB.Move(((pageNum-1) * session("recordsPerPage")))' position cursor
%>
		<tr class='tableHeading2'>
		  <td align='left' valign='bottom' colspan='2' height='18'><a href="javascript:sortColumn('categoryName')" class='tableHeadingLink'>Category name</a></td>
		  <td align='center' valign='bottom'><a href="javascript:sortColumn('catID')" class='tableHeadingLink'>ID#</a></td>
		  <td align='left' valign='bottom'>&nbsp;</td>
		  <td align='left' valign='bottom'>&nbsp;</td>
		</tr>
<%
		call hr() ' ../ssi/functions_record_display
		
		rowFormat = "tableFont"
		Do While Not rsDB.EOF
'			row 1
			ID = rsDB("catID")
			IDLink = "<a href='" & frameName & "_edit.asp?ID=" & ID & "' class='tableLink'>" & ID & "</a>"
			
			categoryName = rsDB("categoryName")
			if isNull(categoryName) or categoryName = "" then categoryName = "No name on file"
			
			if not CBool(rsDB("activeRecord")) then categoryName = "<strike>" & categoryName & "</strike>"
			categoryNameLink = "<a href='" & frameName & "_edit.asp?ID=" & ID & "' class='tableLink'>" & categoryName & "</a>"
			
			previewLink = "<a href=""javascript:openPopupWindow('../" & application("itemListsFolder") & "/category_" & ID & ".asp',600,800);""><img src='../images/system/icon_system_category_display.gif' width='18' height='18' border='0'></a>"
			if not CBool(rsDB("activeRecord")) then previewLink = "&nbsp;"
			
			delLink = "<a href='javascript:addDel(" & ID & ")' onMouseOver='delHov(" & ID & ")' onMouseOut='delOut(" & ID & ")'><img src='../images/system/icon_delete.gif' name='del" & ID & "' width='20' height='20' border='0' alt='Select this " & pageSingle & " to be deleted'></a>"
			if not session("adminAccess") then delLink = "&nbsp;"
			if not CBool(rsDB("activeRecord")) then delLink = "&nbsp;"
				
			Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
			Response.Write("<td colspan='2' height='22'><b>" & categoryNameLink & "</b></td>" & chr(10))
			Response.Write("<td align='right'>" & IDLink & "&nbsp;</td>" & chr(10))
			Response.Write("<td>" & previewLink & "</td>" & chr(10))
			Response.Write("<td><input type='hidden' name='box" & ID & "' value='false'>" & delLink & "</td>" & chr(10))
			Response.Write("</tr>" & chr(10))

'			row 2
			keywords = addSpace(rsDB("keywords"))' ../ssi/functions_record_display - &nbsp;
			if keywords <> "&nbsp;" then
				keywords = "<i>Title tag:</i>&nbsp;" & keywords	
				Response.Write("<tr class='" & rowFormat & "'>" & chr(10))' create keywords text on second line
				Response.Write("<td>&nbsp;</td>" & chr(10))
				Response.Write("<td colspan='" & colSpan-3 & "'>" & keywords & "</td>" & chr(10))
				Response.Write("<td colspan='2'>&nbsp;</td>" & chr(10))
				Response.Write("</tr>" & chr(10))
			end if
			
'			row 3
			desc = addSpace(rsDB("desc"))' ../ssi/functions_record_display - &nbsp;
			if desc <> "&nbsp;" then
				desc = "<i>Meta description tag:</i>&nbsp;" & desc	
				Response.Write("<tr class='" & rowFormat & "'>" & chr(10))' create description text on third line
				Response.Write("<td>&nbsp;</td>" & chr(10))
				Response.Write("<td colspan='" & colSpan-3 & "'>" & desc & "</td>" & chr(10))
				Response.Write("<td colspan='2'>&nbsp;</td>" & chr(10))
				Response.Write("</tr>" & chr(10))
			end if

			Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
			Response.Write("<td colspan='" & colSpan & "'>&nbsp;</td>" & chr(10))
			Response.Write("</tr>" & chr(10))' line space
			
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
	call showRecordCount(rCount,pageSingle,pageMultiple,rCountText,allRecords,frameName)' ../ssi/functions_record_display  6/11/2002
	
'	++++++	items per page display
	if rCount > session("recordsPerPage") then
		call showPages(rCount,session("recordsPerPage"),pageNum,frameName) ' ../ssi/functions_record_display
	end if
%>
  <tr>
	<td align='right'>&nbsp;<a href="javascript:deleteSelected();" onMouseOver="sendHov();" onMouseOut="sendOut();"><img src='../images/spacer.gif' name="delSelected" width="100" height="22" border='0'></a></td>
  </tr>
		
  </form>
		
  <tr>
	<td>
	  <form method='post' action='<%=frameName%>.asp?search=yes' id='searchForm' name='searchForm'>
	  <input type='hidden' name='sortBy' value="<%=sortBy%>">
	  <input type='hidden' name="lowHigh" value="<%=lowHigh%>">Search:&nbsp;
	    <select class='selectFieldFormat' name='searchField' onChange='document.searchForm.searchText.focus();'>
		  <option value='select'>- Select a field</option>
		  <option value='catID' <%=catIDSearch%>>Category ID#</option>
		  <option value='categoryName' <%=categoryNameSearch%>>Category name</option>
		  <option value='activeRecord' <%=activeRecordSearch%>>Active categories</option>
		  <option value='inActiveRecord' <%=inActiveRecordSearch%>>In-Active categories</option>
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
