<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_products.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_accounts.asp'-->
<!-- dim orderTypes() -->
<%

	CodePage = 65001
	Response.CharSet = "8859-1"

	Set rsDB = Server.CreateObject("ADODB.RecordSet")

	itemPosition = Request.QueryString("itemPosition")
'	onLoad = "onLoad='document.findItem.searchText.focus();document.findItem.searchText.select();'"
	infoText = "Find items in the " & application("companyName") & " database by entering text to search<br>for or use the drop down menus."
	
	orderTypeID = Request.QueryString("ot")
	if not isNumeric(orderTypeID) or orderTypeID = "" or isNull(orderTypeID) then orderTypeID = 6 ' error
	
'	+++++	Define page vars
	pageSingle = "item"
	pageMultiple = "items"
	rCountText = "<!-!> on file."'	<!-!> is replaced on display
	frameName = "orders_item_lookup"
	colSpan = 9
	tableWidth = 600
	
	pageTitle = "Find An Item for a " & orderTypes(0,orderTypeID) & " Order" ' functions_accounts
		
	pageIconHtml = "<img src='../images/spacer.gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
	function setInfo( theItemID,theItemPrice,theItemNum,theItemName ) {
		opener.document.editForm.itemID<%=itemPosition%>.value = theItemID;
		opener.document.editForm.itemPrice<%=itemPosition%>.value = theItemPrice;
		opener.document.editForm.itemNum<%=itemPosition%>.value = theItemNum;
		opener.document.editForm.itemName<%=itemPosition%>.value = theItemName;
		opener.document.editForm.itemQty<%=itemPosition%>.value = '1';
		opener.document.editForm.itemQty<%=itemPosition%>.focus();
		opener.document.editForm.itemQty<%=itemPosition%>.select();
		opener.window.focus();
		window.close();
		} // setInfo
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 200px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 200px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body <%=onLoad%> class="popupBody" leftmargin="0" rightmargin="0" topmargin="10" bottommargin="0" marginheight="10" marginwidth="0">

<form method="post" action="orders_item_lookup.asp?ot=<%=orderTypeID%>&search=yes&amp;searchField=productSearch&itemPosition=<%=itemPosition%>" id="findItem" name="findItem">

<p align="center"><a href="javaScript:opener.window.focus();window.close();"><img src="../images/banner_admin.gif" border="0" WIDTH="580" HEIGHT="74"></a></p>

<%
'	set global vars
'	catID = 0
'	depID = 0
'	manID = 0
'	supplierID = 0
'	itemSearchText = ""

	call listRecords()

	colspan = 4
%>

<div align="center"><center>
<table class="tableStyle2a" border="0" cellspacing="0" cellpadding="0" width="<%=tableWidth%>">
  <tr class="heading1">
	<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
	<td width="140"><img src="../images/spacer.gif" width="140" height="1"></td>
	<td width="220"><img src="../images/spacer.gif" width="220" height="1"></td>
	<td width="<%=tableWidth-380%>"><img src="../images/spacer.gif" width="<%=tableWidth-380%>" height="1"></td>
  </tr>
  <tr class="heading1">
    <td class="tableStyle2aDiv" align="left" colspan="<%=colSpan-1%>" height='26'><%=pageTitle%></td>
    <td class="tableStyle2aDiv" align="right" valign="bottom"><%=pageIconHtml%></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" class="formField"><%=infoText%><br>&nbsp;</td>
  </tr>
  <tr class="formField">
	 <td colspan="2" align="right" height="36">Search for text:&nbsp;</td>
     <td><input type="text" class="editFormTextFormat" name="searchText" size="30" value="<%if not isNumeric(Session("searchText")) then Response.Write(Session("searchText"))%>"></td>
     <td colspan="<%=colSpan-3%>"><input type="submit" class="submit" value="Search" name="nameSubmit"></td>
  </tr>
</form>

<form method="post" action="<%=frameName%>.asp?ot=<%=orderTypeID%>&search=yes&amp;searchField=catID&amp;itemPosition=<%=itemPosition%>" id="catSearch" name="catSearch">
    <tr>
      <td colspan="2" align="right" height="36" class="formField">Category:&nbsp;</td>
      <td class="formField"><!--#include virtual='/generated/menu_cats.htm'--></select></td>
      <td colspan="<%=colSpan-3%>"><input type="submit" class="submit" value="Search" name="catSubmit"></td>
    </tr>
</form>

  <tr class="formField">
	 <td colspan="2" align="right" height="36">&nbsp;</td>
     <td><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='?search=yes&searchField=all&ot=<%=orderTypeID%>&itemPosition=<%=itemPosition%>' class='linkMed'>View all items</a></td>
     <td colspan="<%=colSpan-3%>"></td>
  </tr>

<!--<form method="post" action="<%=frameName%>.asp?ot=<%=orderTypeID%>&search=yes&amp;searchField=supplierID&amp;itemPosition=<%=itemPosition%>" id="supplierSearch" name="supplierSearch">    <tr>      <td colspan="2" align="right" height="36" class="formField">Supplier:&nbsp;</td>      <td class="formField"><select class="editFormSelectFieldFormat" name="searchText" size="1" onChange="document.supplierSearch.submit()">		<option value="0">- Search By Supplier</option><%'	    SQL = "SELECT suppliers.supplierID, suppliers.supplierName FROM suppliers ORDER BY supplierName"'		rsDB.Open SQL, productsConn, 0,1'	    while not rsDB.EOF'			Response.Write("<option value='" & rsDB("supplierID") & "'" )'			If supplierID = rsDB("supplierID") then Response.Write(" selected") end if'			Response.Write(">" & rsDB("supplierName") & "</option>" & chr(10))'			rsDB.MoveNext'		wend'		rsDB.Close				set rsDB = nothing%>	  </select></td>      <td colspan="<%=colSpan-3%>"><input type="submit" class="submit" value="Search" name="supplierSubmit"></td>    </tr></form>-->
  <tr>
	<td align="center" colspan="<%=colSpan%>">&nbsp;<br><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:opener.window.focus();window.close();" class="linkMed">Close this window</a>&nbsp;<img src="../images/nav_dot.gif" width="10" height="18"></div>
  </tr>
</table>

<p>&nbsp;</p>
<p>&nbsp;</p>
<p>&nbsp;</p>
<p>&nbsp;</p>
<p>&nbsp;</p>

</body>
</html>

<%
	sub listRecords()
		if Request.QueryString("search") = "yes" then
		
'			determine search state
			select case Request.QueryString("search")
				case "yes"
					Session("searchField") = Request.Form("searchField")' post form field
					Session("searchText") = Request.Form("searchText")' post form field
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
				case "productSearch"
					noSpacesSearchText = replace(Session("searchText")," ","")
			'		SQLsearch = " WHERE (itemName LIKE ""%" & Session("searchText") & "%"") OR (itemName LIKE ""%" & noSpacesSearchText & "%"") OR (itemNum LIKE ""%" & Session("searchText") & "%"") OR (itemID LIKE ""%" & Session("searchText") & "%"") OR ( description LIKE ""%" & Session("searchText") & "%"") OR (description LIKE ""%" & noSpacesSearchText & "%"") OR ( categoryName LIKE ""%" & Session("searchText") & "%"") OR ( categoryName LIKE ""%" & noSpacesSearchText & "%"")"
					SQLsearch = " WHERE (itemName LIKE ""%" & Session("searchText") & "%"") OR (itemName LIKE ""%" & noSpacesSearchText & "%"") OR (itemNum LIKE ""%" & Session("searchText") & "%"") OR (itemID LIKE ""%" & Session("searchText") & "%"")"
					rCountText = "<!-!> containing the search phrase '" & Session("searchText") & "' on file."
					searchPageTitle = "Items matching '" & Session("searchText") & "'."' in the item name, number, description, manufacturer name or item ID."
				case "itemName"
					SQLsearch = " WHERE (itemName LIKE ""%" & Session("searchText") & "%"") OR (itemNum LIKE ""%" & Session("searchText") & "%"") OR (itemID LIKE ""%" & Session("searchText") & "%"")"
					rCountText = "<!-!> with '" & Session("searchText") & "' in the item name on file."
					sortBy = "itemName"
					itemSearchText = Session("searchText")
					searchPageTitle = "Items with '" & Session("searchText") & "' in the name."
				case "itemID"
					if not isNumeric(Session("searchText")) then Session("searchText") = 0
					SQLsearch = " WHERE itemID =" & Session("searchText")
					rCountText = "<!-!> with '" & Session("searchText") & "' as an item ID number on file."
					searchPageTitle = "Items with '" & Session("searchText") & "' in the itemID #."
				case "itemNum"
					SQLsearch = " WHERE (itemNum LIKE ""%" & Session("searchText") & "%"")"
					rCountText = "<!-!> with '" & Session("searchText") & "' as an item number on file."
					sortBy = "itemNum"
					searchPageTitle = "Items with '" & Session("searchText") & "' in the PS item number."
'				case "manName"
'					SQLsearch = " WHERE ( manName LIKE ""%" & Session("searchText") & "%"")"
'					if Session("searchText") = "" then SQLsearch = " WHERE manName=''"' do not search for '' - returns all records
'					rCountText = "<!-!> with '" & Session("searchText") & "' as the manufacturer on file."
'					sortBy = "manName"
'					searchPageTitle = "Items from the manufacturer '" & Session("searchText") & "'."
'				case "manID"
'					SQLsearch = " WHERE items.manID=" & Session("searchText")
'					rCountText = "<!-!> from this manufacturer on file."
'					searchPageTitle = "Items from the manufacturer '" & getManufacturerName(Session("searchText")) & "'."
		'		case "supplierName"
		'			SQLsearch = " WHERE ( supplierName LIKE ""%" & Session("searchText") & "%"")"
		'			if Session("searchText") = "" then SQLsearch = " WHERE supplierName=''"' do not search for '' - returns all records
		'			rCountText = "<!-!> with '" & Session("searchText") & "' in the supplier name on file."
		'			searchPageTitle = "Search for items from the supplier '" & Session("searchText") & "'."
				case "supplierID"
					SQLsearch = " WHERE items.supplierID=" & Session("searchText")
					rCountText = "<!-!> in the supplier name on file."
					searchPageTitle = "Items from the supplier '" & getSupplierName(Session("searchText")) & "'."
				case "catID"
					SQLsearch = " WHERE (items.catID = " & Session("searchText") & ")"
					rCountText = "<!-!> in the " & lCase(getCategoryName( Session("searchText") ) ) & " category on file."
					if isNumeric(Session("searchText")) then catID = int(Session("searchText"))
					searchPageTitle = "Items in the '" & getCategoryName(Session("searchText")) & "' category."
'				case "depID"
'					SQLsearch = " WHERE (items.depID = " & Session("searchText") & ")"
'					rCountText = "<!-!> in the " & lCase(getDepartmentName( Session("searchText") ) ) & " department on file."
'					if isNumeric(Session("searchText")) then depID = int(Session("searchText"))
'					searchPageTitle = "Items in the '" & getDepartmentName(Session("searchText")) & "' department."
				case "all"
					SQLsearch = " WHERE itemID > 0 AND items.activeRecord=1"' & yearFilter' show all
					Session("searchText") = " "
				case else
			'		SQLsearch = " WHERE itemID > 0 AND items.activeRecord=true"' & yearFilter' show all
					SQLsearch = " WHERE itemID=0 "' show none
					rCountText = " <!-!>" & yearFilterText & " on file."
					allRecords = true
			end select
			
			if not allRecords and Session("searchText") = "" then SQLsearch = " WHERE itemID=0"
			allRecords = true ' default so the 'Show all' link does not display
					
'			SQL = "SELECT items.itemID, items.catID, items.supplierID, items.itemNum, items.itemName, items.activeRecord, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.clearancePrice, items.clearanceItem, items.itemStock, category.categoryName, manufacturers.manName FROM (items LEFT JOIN manufacturers ON items.manID=manufacturers.manID) LEFT JOIN category ON items.catID=category.catID " & SQLsearch
			SQL = "SELECT items.itemID, items.catID, items.supplierID, items.itemNum, items.itemName, items.activeRecord, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.itemPrice6, items.clearancePrice, items.clearanceItem, items.itemStock, category.categoryName FROM products.items LEFT JOIN products.category ON items.catID=category.catID " & SQLsearch
'			Response.Write("SQL=" & SQL)
'			Response.Flush
			rsDB.CursorLocation = 3
			rsDB.Open SQL, productsConn,1,1
			if rsDB.EOF or Session("searchText") = "" then ' no items found
				infoText = "&nbsp;<br><img src='../images/system/icon_ex.gif' width='18' height='18'>&nbsp;"
				if Session("searchText") = "0" then
					infoText = infoText & "<font color='#990000'>Please select an option from one of the drop down menus."
					else
						infoText = infoText & "<font color='#990000'>No matches were found for '" & Session("searchText") & "'.</font>"
				end if
				else ' items found - list them
%>
				<div align="center"><center>
				<table class="tableStyle2a" border="0" cellspacing="0" cellpadding="0" width="<%=tableWidth%>">
				  <tr class="heading1">
					<td width="60"><img src="../images/spacer.gif" width="60" height="1" border="0"></td>
					<!-- <td width="90"><img src="../images/spacer.gif" width="90" height="1" border="0"></td>--><!-- manName -->
					<td width="<%=tableWidth-440%>"><img src="../images/spacer.gif" width="<%=tableWidth-440%>" height="1"></td>
					<td width="60"><img src="../images/spacer.gif" width="60" height="1" border="0"></td><!--price-->
					<td width="60"><img src="../images/spacer.gif" width="60" height="1" border="0"></td>
					<td width="60"><img src="../images/spacer.gif" width="60" height="1" border="0"></td>
					<td width="60"><img src="../images/spacer.gif" width="60" height="1" border="0"></td>
					<td width="60"><img src="../images/spacer.gif" width="60" height="1" border="0"></td>					
					<td width="60"><img src="../images/spacer.gif" width="60" height="1" border="0"></td>					
					<td width="20"><img src="../images/spacer.gif" width="20" height="1" border="0"></td>
				  </tr>
				  <tr class="heading1">
				    <td class="tableStyle2aDiv" align="left" colspan="<%=colSpan%>" height='26'><%=searchPageTitle%></td>
				  </tr>
<%					
					rCount = rsDB.RecordCount
			'		Response.Write("<tr><td class='fontMed' align='center' colspan='" & colSpan & "'>" & rCount & " items were found with '" & Session("searchText") & "' in the name.<br>Click on the item # or name to enter it in the order.<br>&nbsp;</td></tr>" & chr(10))
			'		Response.Write("<tr><td class='fontMed' align='left' colspan='" & colSpan & "'><b>Click on the item # or name to enter it in the order.</b><br>&nbsp;</td></tr>" & chr(10))
					Response.Write("<tr><td class='fontMed' align='left' colspan='" & colSpan & "'><b>Click on the item name to enter it in the order.</b><br>&nbsp;</td></tr>" & chr(10))
					Response.Write("<tr class='tableHeading2'>" & chr(10))
				'	Response.Write("	<td valign='bottom' align='center' height='18'>Item #&nbsp;</td>" & chr(10))
				'	Response.Write("	<td valign='bottom'>Manufacturer</td>" & chr(10))
					Response.Write("	<td valign='bottom' height='18' colspan='2'>Item Name</td>" & chr(10))
					Response.Write("	<td valign='bottom' align='center' val>For<br>Profit</td>" & chr(10))
					Response.Write("	<td valign='bottom' align='center'>Non<br>Profit</td>" & chr(10))
					Response.Write("	<td valign='bottom' align='center'>Govern.</td>" & chr(10))
					Response.Write("	<td valign='bottom' align='center'>CGU<br>Student</td>" & chr(10))
					Response.Write("	<td valign='bottom' align='center'>Research</td>" & chr(10))
					Response.Write("	<td valign='bottom' align='center'>Non-CGU<br>Student</td>" & chr(10))
					Response.Write("	<td valign='bottom' align='center'>")
'					if application("stockSystem") = "track" then
'						Response.Write("Stock")
'						else
							Response.Write("&nbsp;")
'					end if
					Response.Write("</td></tr>" & chr(10))
					
					call hr() ' ../ssi/functions_record_display
						
					infoText = "Look for another item:"
					itemStock = "&nbsp;"
					rowFormat = "tableFont"
					while not rsDB.EOF
				'		itemPrice = getPrice(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))'  ../ssi/functions_products 
				'		priceToDisplay = getPriceText(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))'  ../ssi/functions_products 
					'	itemWholesaleCost = currencyTest(rsDB("itemWholesaleCost")) ' functions_record_display
						orderTypes(1,0) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
						orderTypes(1,1) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
						orderTypes(1,2) = currencyTest(rsDB("itemPrice2")) ' functions_record_display
						orderTypes(1,3) = currencyTest(rsDB("itemPrice3")) ' functions_record_display
						orderTypes(1,4) = currencyTest(rsDB("itemPrice4")) ' functions_record_display
						orderTypes(1,5) = currencyTest(rsDB("itemPrice5")) ' functions_record_display
						orderTypes(1,6) = currencyTest(rsDB("itemPrice6")) ' functions_record_display
						orderTypes(1,7) = orderTypes(1,1)
					
						itemPrice = 0
						if isNumeric(orderTypes(1,orderTypeID)) then itemPrice = cDbl(orderTypes(1,orderTypeID))
						
						itemID = rsDB("itemID")
			
						itemNum = rsDB("itemNum")
						if not isNull(itemNum) then itemNum = left(itemNum,15)
						
				'		manName = addSpace(rsDB("manName"))	' ../ssi/functions_record_display - &nbsp;		
				'		if len(manName) > 12 then manName = left(manName,11) & ".."
					
				'		manID = rsDB("manID")
				'		manName = addSpace(rsDB("manName"))	' ../ssi/functions_record_display - &nbsp;		
				'		manLink = "<a href='" & frameName & ".asp?itemPosition=" & itemPosition & "&search=yes&searchField=manID&searchText=" & manID & "' class='tableLink'>" & manName & "</a>"

						itemName = rsDB("itemName")
						if not isNull(itemName) then itemName = left(itemName,50)
						
						linkHtml = "<a href='javascript:setInfo(""" & itemID & """,""" & itemPrice & """,""" & itemNum & """,""" & replace(replace(itemName,"'",""),chr(34),"") & """);' class='tableLink'>"
'						itemNumLink = linkHtml & itemNum & "</a>"
						itemNameLink = linkHtml & itemName & "</a>"
						
						previewLink = "<a href='../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "' target='_blank' class='tableLink'><img src='../images/system/icon_preview.gif' width='18' height='18' border='0'></a>"
						
						activeRecordLink = "&nbsp;"
						if CBool(rsDB("activeRecord")) then
							activeRecordLink = "<img src='../images/system/icon_check.gif' width='18' height='18'>"
						end if
					
						if application("stockSystem") = "track" then itemStock = rsDB("itemStock")' track / noTrack
												
						Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
					'	Response.Write("<td align='right'>" & itemNumLink & "&nbsp;&nbsp;</td>" & chr(10))
					'	Response.Write("<td>" & manLink & "</td>" & chr(10))
						Response.Write("<td colspan='2'>" & itemNameLink & "</td>" & chr(10))
					'	Response.Write("<td colspan='2'>" & itemNumLink & ":&nbsp;" & itemNameLink & "</td>" & chr(10))
					'	Response.Write("<td align='right'>" & priceToDisplay & "&nbsp;&nbsp;</td>" & chr(10))
					'	Response.Write("<td align='right'>" & itemWholesaleCost & "&nbsp;&nbsp;</td>" & chr(10))
						Response.Write("<td align='right'>" & linkHtml & orderTypes(1,1) & "</a>&nbsp;&nbsp;</td>" & chr(10))
						Response.Write("<td align='right'>" & linkHtml & orderTypes(1,2) & "</a>&nbsp;&nbsp;</td>" & chr(10))
						Response.Write("<td align='right'>" & linkHtml & orderTypes(1,3) & "</a>&nbsp;&nbsp;</td>" & chr(10))
						Response.Write("<td align='right'>" & linkHtml & orderTypes(1,4) & "</a>&nbsp;&nbsp;</td>" & chr(10))
						Response.Write("<td align='right'>" & linkHtml & orderTypes(1,5) & "</a>&nbsp;&nbsp;</td>" & chr(10))
						Response.Write("<td align='right'>" & linkHtml & orderTypes(1,6) & "</a>&nbsp;&nbsp;</td>" & chr(10))
						Response.Write("<td align='center'>" & previewLink & "</td>" & chr(10))
'						Response.Write("<td align='center'>" & itemStock & "</td>" & chr(10))
						Response.Write("</tr>" & chr(10))
						
						if rowFormat = "tableFont" then
							rowFormat = "tableFont2"
							else
								rowFormat = "tableFont"
						end if
	
						rsDB.MoveNext
					wend
					call (hr) ' functions_record_display
					
					rsDB.MoveFirst ' reload first entry values for default drop down menu selections
  					catID = rsDB("catID")
			'		depID = rsDB("depID")
			'		manID = rsDB("manID")
					supplierID = rsDB("supplierID")
%>
					</table>
					</center></div>

					<div align="center"><center>
					<table class="fontMed" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
<%
					colSpan = 1
					call showRecordCount(rCount,pageSingle,pageMultiple,rCountText,allRecords,frameName)' ../ssi/functions_record_display

%>
					</table>
					</center></div>
					&nbsp;<br>
<%
			end if
			rsDB.Close
		end if ' findItems
	end sub
%>