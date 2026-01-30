<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_products.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
	CodePage = 65001
	Response.CharSet = "8859-1"

	
'	+++++	Define page vars
	pageSingle = "item"
	pageMultiple = "items"
	rCountText = "<!-!> on file."'	<!-!> is replaced on display
	frameName = "products"
	tableWidth = 600
	colSpan = 9
	
	pageTitle = "Product Management"
'	SQLaccountType = " AND (accountType>0) "
	
	Set rsDB = Server.CreateObject("ADODB.Recordset")
	
'	+++++	Set up record count text
	if lcase(session("productYear")) <> "all" then
	'	yearFilter = " AND (items.dateAdded >= #1/1/" & session("productYear") & "# AND items.dateAdded <= #12/31/" & session("productYear") & "#)"
	'	yearFilter = " AND (dateUpdated >= #1/1/" & session("productYear") & "# AND dateUpdated <= #12/31/" & session("productYear") & "#)"
		yearFilter = " AND (items.dateUpdated >= '" & session("productYear") & "-01-01' AND items.dateUpdated <= '" & session("productYear") & "-12-31')"
		yearFilterText = " from the year " & session("productYear")
		else
			yearFilterText = " from all years"
	end if

'	+++++	Determine search state
	select case Request.QueryString("search")
		case "yes"
			Session("searchField") = Request.Form("searchField") ' look for form field first
			Session("searchText") = Request.Form("searchText") ' look for form field first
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
	
'	if Session("searchText") <> "" and Session("searchField") <> "" and isNumeric(Session("searchText")) and Session("searchField") <> "year" then Session("searchField") = "itemID"
	
'	+++++	Set up search criteria for SQL SELECT statement
	select case Session("searchField")
		case "itemID"
		'	SQLsearch = " WHERE items.itemID LIKE ""%" & Session("searchText") & "%"" AND items.activeRecord=true"
			SQLsearch = " WHERE items.itemID=" & Session("searchText")'& " AND items.activeRecord=true"
			rCountText = "<!-!> with '" & Session("searchText") & "' as an item ID number on file."
			itemIDSearch = " selected"

		case "itemName"
'			SQLsearch = " WHERE (itemName LIKE ""%" & Session("searchText") & "%"") OR (itemNum LIKE ""%" & Session("searchText") & "%"") OR (itemID LIKE ""%" & Session("searchText") & "%"") OR (manName LIKE ""%" & Session("searchText") & "%"")"
			SQLsearch = " WHERE (itemName LIKE ""%" & Session("searchText") & "%"") OR (itemNum LIKE ""%" & Session("searchText") & "%"") OR (itemID LIKE ""%" & Session("searchText") & "%"")"
			rCountText = "<!-!> with '" & Session("searchText") & "' in the item name on file."
			itemNameSearch = " selected"
			sortBy = "itemName"
		
		case "itemNum"
			SQLsearch = " WHERE (itemNum LIKE ""%" & Session("searchText") & "%"")"
			rCountText = "<!-!> with '" & Session("searchText") & "' as an item number on file."
			itemNumSearch = " selected"
			sortBy = "itemNum"
		
		case "manName"
			SQLsearch = " WHERE ( manName LIKE ""%" & Session("searchText") & "%"")"
			if Session("searchText") = "" then SQLsearch = " WHERE manName=''"' do not search for '' - returns all records
			rCountText = "<!-!> with '" & Session("searchText") & "' as the manufacturer on file."
	'		categoryName = "Search for products by manufacturer"
			manNameSearch = " selected"
			sortBy = "manName"
			
		case "manID"
			SQLsearch = " WHERE items.manID=" & Session("searchText")
			rCountText = "<!-!> from this manufacturer on file."
			manIDSearch = " selected"
			pageTitleExtra = ": <small><small>Manufacturer " & getManufacturerName(Session("searchText")) & "</small></small>"
	
		case "supplierID"
			SQLsearch = " WHERE items.supplierID=" & Session("searchText")
			rCountText = "<!-!> in the supplier name on file."
	'		categoryName = "Search for products by supplier"
			supplierIDSearch = " selected"
			pageTitleExtra = ": <small><small>Supplier " & getSupplierName(Session("searchText")) & "</small></small>"
			
		case "catID"
			SQLsearch = " WHERE (items.catID = " & Session("searchText") & ")"
			rCountText = "<!-!> in the " & lCase(getCategoryName( Session("searchText") ) ) & " category on file."
			if isNumeric(Session("searchText")) then catID = int(Session("searchText"))
			catIDSearch = " selected"
			pageTitleExtra = ": <small><small>Category " & getCategoryName(Session("searchText")) & "</small></small>"
			
		case "depID"
			SQLsearch = " WHERE (items.depID = " & Session("searchText") & ")"
			rCountText = "<!-!> in the " & lCase(getDepartmentName( Session("searchText") ) ) & " department on file."
			if isNumeric(Session("searchText")) then depID = int(Session("searchText"))
			depIDSearch = " selected"
			pageTitleExtra = ": <small><small>Department " & getDepartmentName(Session("searchText")) & "</small></small>"
			
		case "zeroStockProducts" ' from tools.asp
			SQLsearch = " WHERE itemStock < 1"
			rCountText = "<!-!> with a stock quantity of zero from all years on file."
			yearFilter = ""
			yearFilterText = " from all years"
			Session("searchText") = " " ' trick system to display results
			zeroStockProductsSearch = " selected"
							
		case "dateAdded"
			if isDate(Session("searchText")) then
				SQLsearch = " WHERE items.dateAdded='" & formatDate(Session("searchText")) & "' AND items.activeRecord=1"
				rCountText = "<!-!> added '" & Session("searchText") & "' on file."
				else
					SQLsearch = " WHERE items.itemID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Please enter a proper date in the format month/day/year."
			end if	
			dateAddedSearch = " selected"
			
		case "dateUpdated"
			if isDate(Session("searchText")) then
				SQLsearch = " WHERE items.dateUpdated='" & formatDate(Session("searchText")) & "' AND items.activeRecord=1"
				rCountText = "<!-!> added '" & Session("searchText") & "' on file."
				else
					SQLsearch = " WHERE items.itemID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Please enter a proper date in the format month/day/year."
			end if	
			dateUpdatedSearch = " selected"
			
		case "year"
			if isNumeric(Session("searchText")) then
				startDate = dateSerial(Session("searchText"),1,1)
				endDate = dateSerial(Session("searchText"),12,31)
				SQLsearch = " WHERE ( items.dateAdded BETWEEN '" & formatDate(startDate) & "' AND '" & formatDate(endDate) & "') AND items.activeRecord=1"
				rCountText = "<!-!> added in the year " & Session("searchText") & " on file."
				else
					SQLsearch = " WHERE items.itemID=0"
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
					SQLsearch = " WHERE ( items.dateAdded BETWEEN '" & formatDate(startDate) & "' AND '" & formatDate(endDate) & "') AND items.activeRecord=1"
					rCountText = "<!-!> added in " & monthName(theMonth) & " of " & theYear & " on file."
					else
						badSearch = true
				end if
				else
					badSearch = true
			end if
			if badSearch then
				SQLsearch = " WHERE items.itemID=0"
				rCountText = "Error searching for '" & Session("searchText") & "'.  Enter a proper month/year as: 1/2001"
			end if			
			monthYearSearch = " selected"
			
		case "activeRecord"
			yearFilter = ""
			yearFilterText = " from all years"
			SQLsearch = " WHERE items.activeRecord=1"' & yearFilter
			rCountText = "<!-!> set as active" & yearFilterText & " on file."
			Session("searchText") = " " ' trick system to display results
			activeRecordSearch = " selected"
		
		case "inActiveRecord" ' from tools.asp also
			yearFilter = ""
			yearFilterText = " from all years"
			SQLsearch = " WHERE items.activeRecord=0"' & yearFilter
			rCountText = "<!-!> marked as in-active" & yearFilterText & " on file."
			Session("searchText") = " " ' trick system to display results
			inActiveRecordSearch = " selected"
			
		case "featured"
			yearFilter = ""
			yearFilterText = " from all years"
			SQLsearch = " WHERE items.featuredItem=1"' & yearFilter
			rCountText = "<!-!> set as 'featured'" & yearFilterText & " on file."
			Session("searchText") = " " ' trick system to display results
			featuredRecordSearch = " selected"
					
		case else
			SQLsearch = " WHERE items.itemID > 0 AND items.activeRecord=1" & yearFilter' show all
			rCountText = " <!-!>" & yearFilterText & " on file."
			allRecords = true
	end select

	if not allRecords and Session("searchText") = "" then SQLsearch = " WHERE itemID=0"
		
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
		case "itemID"
			orderBy = " ORDER BY itemID " & sortOrder
		case "itemNum"
			orderBy = " ORDER BY itemNum " & sortOrder & ", items.catID"
		case "itemName"
			orderBy = " ORDER BY itemName " & sortOrder & ", items.catID"
		case "itemRetailPrice"
			orderBy = " ORDER BY itemRetailPrice " & sortOrder & ", items.catID"
		case "itemStock"
			orderBy = " ORDER BY itemStock " & sortOrder & ", items.catID"
		case "catID"
			orderBy = " ORDER BY categoryName " & sortOrder & ", itemName"
		case "depID"
			orderBy = " ORDER BY departmentName " & sortOrder & ", itemName"
		case "activeRecord"
			orderBy = " ORDER BY items.activeRecord " & sortOrder
		case else
			orderBy = " ORDER BY itemID DESC"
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
	pageInfoNewHtml = "<a href='" & frameName & "_edit.asp?itemID=0'><img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18' border='0'></a>&nbsp;<a href='" & frameName & "_edit.asp?itemID=0' class='linkMed'>Add a new " & pageSingle & "</a>"
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 160px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 145px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
	<td width='80'><img src='../images/spacer.gif' width='80' height='1'></td><!-- itemNum  -->
	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td><!-- quickEdit  -->
	<td width='<%=tableWidth-390%>' colspan='2'><img src='../images/spacer.gif' width='<%=tableWidth-390%>' height='1'></td><!-- itemName  -->
	<td width='70'><img src='../images/spacer.gif' width='70' height='1'></td><!-- itemRetailPrice  -->
	<td width='30'><img src='../images/spacer.gif' width='30' height='1'></td><!-- itemStock  -->
	<td width='75'><img src='../images/spacer.gif' width='75' height='1'></td><!-- category  -->
	<!--<td width='75'><img src='../images/spacer.gif' width='75' height='1'></td>-><!-- department  -->
	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td><!-- preview  -->
	<td width='20'><img src='../images/spacer.gif' width='20' height="1"></td><!-- delete  -->
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=pageTitle%><%=pageTitleExtra%></td>
    <td class='tableStyle2aDiv' align='right' valign='bottom'><%=pageIconHtml%></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfoNewHtml%><br>&nbsp;</td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'><!-- add drop down menu search options -->
    <table class='tableStyle2a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
	  <tr>
		<td><form method='post' action='<%=frameName%>.asp?search=yes' id='catSearch' name='catSearch'>
		&nbsp;<!--#include virtual='/generated/menu_cats.htm'--></form></td>
		<td><form method="post" action="<%=frameName%>.asp?search=yes&searchField=supplierID" id="supplierSearch" name="supplierSearch">
		&nbsp;<select class='editFormSelectFieldFormat' name="searchText" size="1" onChange="document.supplierSearch.submit();">
		<option value="0">- Search by Supplier</option>
<%
	    SQL = "SELECT suppliers.supplierID, suppliers.supplierName FROM products.suppliers ORDER BY supplierName"
		rsDB.Open SQL, productsConn, 0,1
		while not rsDB.EOF
			Response.Write("<option value='" & rsDB("supplierID") & "'" )
			If supplierID = rsDB("supplierID") then Response.Write(" selected") end if
			Response.Write(">" & rsDB("supplierName") & "</option>" & chr(10))
			rsDB.MoveNext
		wend
		rsDB.Close
%>
	</select></form></td>
	  </tr>
	</table>
	</td>
  </tr>

<form method='post' action='<%=frameName%>_update.asp?task=remove' id='deleteForm' name='deleteForm'>

<%	
  	call displayMsg(msgText) ' ../ssi/functions_record_display
  
	if lCase(Request.QueryString("makeFiles")) = "true" then
		msgText = "All related store web pages for this item have been created <font color='#009900'>successfully</font>.<br>&nbsp;"
		call displayMsg(msgText) ' ../ssi/functions_record_display
	end if
			
	set rsDB = Server.CreateObject("ADODB.Recordset")	
'	SQL = "SELECT items.itemID, items.activeRecord, items.dateAdded, items.dropShip, items.dateUpdated, items.catID, items.depID, items.manID, items.supplierID, items.itemNum, items.itemName, items.itemWholesaleCost, items.itemRetailPrice, items.proPrice, items.clearancePrice, items.clearanceItem, items.itemStock, category.categoryName, departments.departmentName, manufacturers.manName FROM ((items LEFT JOIN category ON items.catID=category.catID) LEFT JOIN departments ON items.depID=departments.depID) LEFT JOIN manufacturers ON items.manID=manufacturers.manID "
	SQL = "SELECT items.itemID, items.activeRecord, items.dateAdded, items.dropShip, items.dateUpdated, items.catID, items.depID, items.manID, items.supplierID, items.itemNum, items.itemName, items.itemRetailPrice, items.clearancePrice, items.clearanceItem, items.itemStock, category.categoryName, departments.departmentName, manufacturers.manName FROM ((products.items LEFT JOIN products.products.category ON items.catID=category.catID) LEFT JOIN products.departments ON items.depID=departments.depID) LEFT JOIN products.manufacturers ON items.manID=manufacturers.manID "
	SQL = SQL & SQLsearch & SQLfilter & orderBy
'	Response.Write("SQL=" & SQL )
	rCount = 0
	rsDB.CursorLocation = 3
	rsDB.Open SQL, productsConn, 1,1
	if not rsDB.BOF AND not rsDB.EOF then ' record(s) found
		rCount = rsDB.recordcount
'		++++++	Items per page display
		if rCount > session("recordsPerPage") then rsDB.Move(((pageNum-1) * session("recordsPerPage")))' position cursor
%>
		  <tr class='tableHeading2'>
			<td  align='left' valign='bottom' height='18'><a href="javascript:sortColumn('itemNum')" class='tableHeadingLink'>Item #</a></td>
			<td  align='left' valign='bottom'>&nbsp;</td>
			<td  align='left' valign='bottom' colspan='2'><a href="javascript:sortColumn('itemName')" class='tableHeadingLink'>Item name</a></td>
			<td  align='right' valign='bottom'><a href="javascript:sortColumn('itemRetailPrice')" class='tableHeadingLink'>Price</a>&nbsp;&nbsp;&nbsp;&nbsp;</td>
			<td  align='center' valign='bottom'><%if application("stockSystem") <> "noTrack" then Response.Write("<a href=""javascript:sortColumn('itemStock')"" class='tableHeadingLink'>Stk.</a>") else Response.Write("&nbsp;")%></td>
			<td  align='center' valign='bottom'><a href="javascript:sortColumn('catID')" class='tableHeadingLink'>Category</a></td>
			<!--<td  align='center' valign='bottom'><a href="javascript:sortColumn('depID')" class='tableHeadingLink'>Department</a></td>-->
			<td  align='center' valign='bottom'>&nbsp;</td><!--
			<td align='center' valign='bottom'><a href="javascript:sortColumn('dateUpdated')" class='tableHeadingLink'>Date<br>updated</a></td>
-->			<td>&nbsp;</td><!--helpIcon-->
		</tr>
<%
		call hr()' ../ssi/functions_record_display
		
		rowFormat = "tableFont"
		itemStock = "&nbsp;"
		Do While Not rsDB.EOF
			dateAdded = setDate(rsDB("dateAdded"))' ../ssi/functions_products
			dateUpdated = setDate(rsDB("dateUpdated"))' ../ssi/functions_products
			
			itemID = rsDB("itemID")
			itemLink = "<a href='" & frameName & "_edit.asp?itemID=" & itemID & "' class='tableLink'>" & itemID & "</a>"
				
			itemNum = addSpace(rsDB("itemNum"))' ../ssi/functions_record_display - &nbsp;
			if len(itemNum) > 10 then itemNum = left(itemNum,10) & ">"
			itemNumLink = "<a href='" & frameName & "_edit.asp?itemID=" & itemID & "' class='tableLink'>" & itemNum & "</a>"
			
	'		quickUpdateLink = "<a href=""javascript:openPopupWindow('products_quick_edit.asp?itemID=" & itemID & "',560,640);""><img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18' border='0' alt='Quick update item'></a>"
			quickUpdateLink = "&nbsp;"
				
			itemName = rsDB("itemName")
			if isNull(itemName) then itemName = "No name on file"
	
	'		if len(itemName) > 38 then itemName = left(itemName,37) & ".."
	'		if rsDB("accountType") = 4 or rsDB("accountType") = 6 or rsDB("accountType") = 8  then itemName = "<font color='#cc9933'>" & itemName & "</font>" ' pro form
			if rsDB("activeRecord") = 0 then itemName = "<strike>" & itemName & "</strike>"
			itemNameLink = "<a href='" & frameName & "_edit.asp?itemID=" & itemID & "' class='tableLink'>" & itemName & "</a>"

			priceToDisplay = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
			
			if application("stockSystem") = "track" then itemStock = rsDB("itemStock") ' track / noTrack
		'	if rsDB("dropShip") then itemStock = itemStock & "<img src='../images/system/icon_system_orders_dropship.gif' width='18' height='18' border='0'>"
			if rsDB("dropShip") then itemStock = "<img src='../images/system/icon_system_orders_dropship.gif' width='18' height='18' border='0'>"
							
			catID = rsDB("catID")
			categoryName = addSpace(rsDB("categoryName"))	' ../ssi/functions_record_display - &nbsp;		
			catLink = "<a href='" & frameName & ".asp?search=yes&searchField=catID&searchText=" & catID & "' class='tableLink'>" & left(categoryName,10) & "</a>"

			depID = addSpace(rsDB("depID"))' ../ssi/functions_record_display - &nbsp;
			departmentName = rsDB("departmentName")				
			depLink = "<a href='" & frameName & ".asp?search=yes&searchField=depID&searchText=" & depID & "' class='tableLink'>" & left(departmentName,10) & "</a>"
	'		depLink = "&nbsp;"
	
		'	previewLink = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18' border='0' alt='Quick update item'>"
			previewLink = "<a href=""javascript:openPopupWindow('../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "',600,800);""><img src='../images/system/icon_system_products_display.gif' width='18' height='18' border='0'></a>"
			if not CBool(rsDB("activeRecord")) then previewLink = "&nbsp;"
			
			delLink = "<a href='javascript:addDel(" & itemID & ")' onMouseOver='delHov(" & itemID & ")' onMouseOut='delOut(" & itemID & ")'><img src='../images/system/icon_delete.gif' name='del" & itemID & "' width='20' height='20' border='0' alt='Select this " & pageSingle & " to be deleted'></a>"
			if not session("adminAccess") then delLink = "&nbsp;"
			if not CBool(rsDB("activeRecord")) then delLink = "&nbsp;"
				
			Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
			Response.Write("<td height='22'>" & itemNumLink & "</td>" & chr(10))
			Response.Write("<td>" & quickUpdateLink & "</td>" & chr(10))
			Response.Write("<td colspan='2'>" & itemNameLink & "</td>" & chr(10))
			Response.Write("<td align='right'>" & priceToDisplay & "&nbsp;</td>" & chr(10))
			Response.Write("<td align='center'>" & itemStock & "</td>" & chr(10))
			Response.Write("<td align='center'>" & catLink & "</td>" & chr(10))
		'	Response.Write("<td align='center'>" & depLink & "</td>" & chr(10))
			Response.Write("<td>" & previewLink & "</td>" & chr(10))
			Response.Write("<td><input type='hidden' name='box" & itemID & "' value='false'>" & delLink & "</td>" & chr(10))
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
	<td height='22'>
	  <form method='post' action='<%=frameName%>.asp?search=yes' id='searchForm' name='searchForm'>
	  <input type='hidden' name='sortBy' value='<%=sortBy%>'>
	  <input type='hidden' name='lowHigh' value='<%=lowHigh%>'>Search:&nbsp;
	    <select class='selectFieldFormat' name='searchField' onChange='document.searchForm.searchText.focus();'>
		  <option value='select'>- Select a search field</option>
		  <option value='itemID' <%=itemIDSearch%>>ID#</option>
		  <option value='itemNum' <%=itemNumSearch%>>Item Number</option>
		  <option value='itemName' <%=itemNameSearch%>>Item name</option>
		  <option value='manName' <%=manNameSearch%>>Manufacturer name</option>
		  <option value='zeroStockProducts' <%=zeroStockProductsSearch%>>Items with a stock of 0</option>
		  <option value='activeRecord' <%=activeRecordSearch%>>Active items</option>
		  <option value='inActiveRecord' <%=inActiveRecordSearch%>>In-Active items</option>
		  <option value='featured' <%=featuredRecordSearch%>>Featured items</option>
		  <option value='phoneNum' <%=phoneNumSearch%>>Phone number</option>
		  <option value='dateAdded' <%=dateAddedSearch%>>Date item added</option>
		  <option value='dateUpdated' <%=dateUpdatedSearch%>>Date item record updated</option>
		  <option value='year' <%=yearSearch%>>Year item added</option>
		  <option value='monthYear' <%=monthYearSearch%>>Month/year item added</option>
		</select>&nbsp;for:&nbsp;<input class='searchTextFormat' name='searchText' size='12' value='<%=session("searchText")%>'>&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:document.searchForm.submit();' class='linkMed'>Do the search</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
