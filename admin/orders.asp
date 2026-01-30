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

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "invoice or order"
	pageMultiple = "invoices or orders"
	rCountText = "<!-!> on file." '	<!-!> is replaced on display
	frameName = "orders"
	tableWidth = 600
	colSpan = 11
	
'	orderTypeLowerBound = 3
'	orderTypeUpperBound = orderTypeCount ' set in ../ssi/functions_leads
'	orderTypeExclude = 7
	
	pageTitle = "Invoice & Order Management"
'	basePageTitle = "<a href='../kb/menu_orders.asp' class='linkHeading'>Orders:</a>&nbsp;"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
'	+++++	Set up record count text
	if lcase(session("orderYear")) <> "all" then
		yearFilter = " AND (orders.dateAdded >= '" & session("orderYear") & "-01-01' AND orders.dateAdded <= '" & session("orderYear") & "-12-31')"
'		yearFilter = " AND (orders.dateUpdated >= #1/1/" & session("orderYear") & "# AND orders.dateUpdated <= #12/31/" & session("orderYear") & "#)"
		yearFilterText = " from the year " & session("orderYear")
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
			if Request.QueryString("searchFilter") <> "" then Session("searchFilter") = Request.QueryString("searchFilter") ' 7/27/6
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

	if Session("searchText") <> "" and isNumeric(Session("searchText")) and Session("searchField") <> "year" then
		if Session("searchField") <> "groupCode" and Session("searchField") <> "invoiceTotal" then Session("searchField") = "orderID"
	end if
	
'	+++++	Set up search criteria for SQL SELECT statement
	select case Session("searchField")
		case "orderID"
			SQLsearch = " WHERE orders.orderID =" & Session("searchText")
			if Session("searchText") = "" or not isNumeric(Session("searchText")) then SQLsearch = " WHERE orders.orderID=0"
			rCountText = "<!-!> with '" & Session("searchText") & "' as an " & pageSingle & " ID number on file."
			orderIDSearch = " selected"
			
		case "groupCode" ' ASI specific
			SQLsearch = " WHERE groupCode =" & Session("searchText")
			if Session("searchText") = "" or not isNumeric(Session("searchText")) then SQLsearch = " WHERE orders.ID=0"
			rCountText = "<!-!> with '" & Session("searchText") & "' as a group code on file."
			groupCodeSearch = " selected"
		'	Session("searchText") = " " ' trick system to display results
			
		case "ID" ' account.ID
			SQLsearch = " WHERE orders.ID =" & Session("searchText")
			if Session("searchText") = "" or not isNumeric(Session("searchText")) then SQLsearch = " WHERE orders.ID=0"
			rCountText = "<!-!> with '" & Session("searchText") & "' as an account ID number on file."
			IDSearch = " selected"
		
		case "fullName"
			if inStr(Session("searchText")," ") > 1 then
				firstName = left(Session("searchText"),inStr(Session("searchText")," ")-1)
				lastName = mid(Session("searchText"),inStr(Session("searchText")," ")+1)
				SQLsearch = " WHERE firstName LIKE '%" & firstName & "%' AND lastName LIKE '%" & lastName & "%'"
				else
					SQLsearch = " WHERE firstName LIKE '%" & Session("searchText") & "%' OR lastName LIKE '%" & Session("searchText") & "%'"
			end if
			rCountText = "<!-!> with '" & Session("searchText") & "' in the name on file."
			fullNameSearch = " selected"
			sortBy = "lastName"
			
		case "invoiceTotal"
			SQLsearch = " WHERE invoiceTotal LIKE '%" & Session("searchText") & "%'"
			rCountText = "<!-!> with a cost of '" & Session("searchText") & "' on file."
			invoiceTotalSearch = " selected"
			
		case "datePaid"
			if isDate(Session("searchText")) then
				SQLsearch = " WHERE datePaid='" & formatDate(Session("searchText")) & "'"
				rCountText = "<!-!> paid '" & Session("searchText") & "' on file."
				else
					SQLsearch = " WHERE account.ID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Please enter a date in the format month/day/year."
			end if	
			datePaidSearch = " selected"
			
		case "shipDate"
			if isDate(Session("searchText")) then
				SQLsearch = " WHERE shipDate='" & formatDate(Session("searchText")) & "'"
				rCountText = "<!-!> shipped '" & Session("searchText") & "' on file."
				else
					SQLsearch = " WHERE account.ID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Please enter a date in the format month/day/year."
			end if	
			shipDateSearch = " selected"
		
		case "dateAdded"
			if isDate(Session("searchText")) then
				SQLsearch = " WHERE orders.dateAdded='" & formatDate(Session("searchText")) & "'"
				rCountText = "<!-!> received '" & Session("searchText") & "' on file."
				else
					SQLsearch = " WHERE account.ID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Please enter a date in the format month/day/year."
			end if	
			dateAddedSearch = " selected"
			
		case "year"
			if isNumeric(Session("searchText")) then
				startDate = dateSerial(Session("searchText"),1,1)
				endDate = dateSerial(Session("searchText"),12,31)
				SQLsearch = " WHERE ( orders.dateAdded BETWEEN '" & formatDate(startDate) & "' AND '" & formatDate(endDate) & "')"
				rCountText = "<!-!> were received in the year " & Session("searchText") & " on file."
				else
					SQLsearch = " WHERE account.ID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Please enter a numeric year."
			end if	
			yearSearch = " selected"
			
		case "monthYear"
			if instr(Session("searchText"),"/") > 0 then
				theMonth = left(Session("searchText"),inStr(Session("searchText"),"/")-1)
				theYear = mid(Session("searchText"),inStrRev(Session("searchText"),"/")+1)
				if isNumeric(theMonth) and isNumeric(theYear) then
					startDate = dateSerial(theYear,theMonth,1)
					endDate = dateSerial(theYear,theMonth+1,1-1)
					SQLsearch = " WHERE ( orders.dateAdded BETWEEN '" & formatDate(startDate) & "' AND '" & formatDate(endDate) & "')"
					rCountText = "<!-!> received in " & monthName(theMonth) & " of " & theYear & " on file."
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
		
		case "allCancelledOrders" ' from tools.asp
			SQLsearch = " WHERE dateCancelled IS NOT NULL"
			rCountText = " cancelled <!-!> from all years on file."
			cancelledOrdersSearch = " selected"
			yearFilter = ""
			Session("searchText") = " " ' trick system to display results
		
		case "oldUnpaidOrders" ' from tools.asp - display all
			SQLsearch = " WHERE datePaid IS NULL and orders.dateAdded < '" & formatDate(dateSerial(year(date),month(date())-2,day(date()))) & "'"
'			SQLsearch = " WHERE orderTypeID > 2 AND datePaid IS NULL AND orders.dateAdded < #" & dateSerial(year(date),month(date())-2,day(date())) & "#"
			rCountText = "<!-!> that are older than 60 days and have not been paid from all years on file."
			cancelledOrdersSearch = " selected"
			yearFilter = ""
			sortBy = "dateAdded"
			Session("searchText") = " " ' trick system to display results
			
		case else
			SQLsearch = " WHERE orderID > 0" & yearFilter
			rCountText = "<!-!>" & yearFilterText & " on file."
'			allRecords = true
			if Session("searchFilter") = "" then allRecords = true
	end select
	
	if not allRecords and Session("searchText") = "" and Session("searchFilter") = "" then SQLsearch = " WHERE orderID=0"
	
'	+++++	Set up filter 5/10/6
	select case session("searchFilter")
		case "paidOrders"
			SQLfilter = " AND (datePaid IS NOT NULL AND dateCancelled IS NULL)" ' AND orderTypeID<>2 & yearFilter
			filterText = "<br>Only <b>Paid Invoices</b> are displayed."
			searchFilterText = "&nbsp;&nbsp;<b>paid</b> invoices"
			paidOrdersSearch = " selected"
			
		case "unpaidOrders"
			SQLfilter = " AND (datePaid IS NULL AND dateCancelled IS NULL)" ' AND orderTypeID<>2 & yearFilter
			filterText = "<br>Only <b>Un-Paid Invoices</b> are displayed."
			searchFilterText = "&nbsp;&nbsp;<b>un-paid</b> invoices"
			unpaidOrdersSearch = " selected"

		case "shippedOrders"
			SQLfilter = " AND (shipDate IS NOT NULL)" ' AND orderTypeID<>2 & yearFilter
			filterText = "<br>Only <b>Invoices (Shipped orders)</b> are displayed."
			searchFilterText = "&nbsp;&nbsp;<b>invoices (shipped orders)</b> "
			shippedOrdersSearch = " selected"
				
		case "unshippedOrders"
			SQLfilter = " AND (shipDate IS NULL AND dateCancelled IS NULL)" ' AND orderTypeID<>2 & yearFilter
			filterText = "<br>Only <b>Un-Shipped Orders</b> are displayed."
			searchFilterText = "&nbsp;&nbsp;<b>un-shipped</b> orders"
			unshippedOrdersSearch = " selected"
				
		case "cancelledOrders"
			SQLfilter = " AND dateCancelled IS NOT NULL" ' & yearFilter
			filterText = "<br>Only <b>Cancelled Orders</b> are displayed."
			searchFilterText = "&nbsp;&nbsp;<b>cancelled</b> orders"
			cancelledOrdersSearch = " selected"
				
'		case "RFQOrders"
'			SQLfilter = " AND orderTypeID=2 " ' & yearFilter
'			filterText = "<br>Only <b>Request For Quotes</b> are displayed."
'			searchFilterText = "&nbsp;&nbsp;<b>Request For Quotes</b>"
'			RFQOrdersSearch = " selected"
				
		case "termsOrders"
			SQLfilter = " AND orders.termsID IS NOT NULL " ' & yearFilter
			filterText = "<br>All <b>Orders and Invoices on Terms</b> are displayed."
			searchFilterText = "&nbsp;&nbsp;<b>All orders and invoices on terms</b>"
			termsOrdersSearch = " selected"
				
		case "termsOrdersUnpaid"
			SQLfilter = " AND orders.termsID IS NOT NULL AND orders.datePaid IS NULL " ' & yearFilter
			filterText = "<br>Only <b>Un-Paid Orders on Terms</b> are displayed."
			searchFilterText = "&nbsp;&nbsp;<b>un-paid orders on terms</b>"
			termsOrdersUnpaidSearch = " selected"
				
		case "retailOrders"
	'		SQLfilter = " AND (orderTypeID=3 OR orderTypeID=5 OR orderTypeID=7) "
			SQLfilter = " AND orderTypeID > 0 "
			filterText = "<br>Only <b>Retail Priced Orders and Invoices</b> are displayed."
			searchFilterText = "&nbsp;&nbsp;<b>retail priced</b> orders and invoices"
			retailOrdersSearch = " selected"
				
		case "ccOrders" '  0=n/a,1=check,2=paypal,3=credit card, 4=cash, 5=other
'			Paid Invoices
			SQLfilter = " AND (datePaid IS NOT NULL AND payMethodID=3) " ' AND orderTypeID<>2
			filterText = "<br>Only <b>Paid Credit Card Invoices</b> are displayed."
			searchFilterText = "&nbsp;&nbsp;<b>Paid Credit Card</b> Invoices"
			ccOrdersSearch = " selected"
			
		case "ppOrders"
			SQLfilter = " AND (datePaid IS NOT NULL AND payMethodID=2) " ' AND orderTypeID<>2
			filterText = "<br>Only <b>Paid PayPal Invoicess</b> are displayed."
			searchFilterText = "&nbsp;&nbsp;<b>Paid PayPal</b> Invoices"
			ppOrdersSearch = " selected"
			
		case "cashOrders"
			SQLfilter = " AND (datePaid IS NOT NULL AND payMethodID=4) " ' AND orderTypeID<>2
			filterText = "<br>Only <b>Paid Cash Invoices</b> are displayed."
			searchFilterText = "&nbsp;&nbsp;<b>Paid Cash</b> Invoices"
			cashOrdersSearch = " selected"
			
		case "checkOrders"
			SQLfilter = " AND (datePaid IS NOT NULL AND payMethodID=1) " ' AND orderTypeID<>2
			filterText = "<br>Only <b>Paid Check Invoices</b> are displayed."
			searchFilterText = "&nbsp;&nbsp;<b>Paid Check</b> Invoices"
			checkOrdersSearch = " selected"
				
		case else ' "all"
			SQLfilter = " AND orderID > 0" ' & yearFilter
'			SQLfilter = " AND (orderTypeID >= " & orderTypeLowerBound & " AND orderTypeID <> " & orderTypeExclude & ")"
'			filterText = " All orders and invoices displayed."
'			searchFilterText = "all orders and invoices"
			allSearch = " selected"
'			allRecords = true
			if Session("searchField") = "" then allRecords = true
	end select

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
		case "groupCode"
			orderBy = " ORDER BY groupCode " & sortOrder
		case "orderID"
			orderBy = " ORDER BY orderID " & sortOrder
		case "dateAdded"
			orderBy = " ORDER BY orders.dateAdded " & sortOrder & ", account.ID " & sortOrder
		case "firstName"
			orderBy = " ORDER BY firstName " & sortOrder
		case "lastName"
			orderBy = " ORDER BY lastName " & sortOrder
		case "invoiceTotal"
			orderBy = " ORDER BY invoiceTotal " & sortOrder & ", account.dateAdded DESC"
		case "datePaid"
			orderBy = " ORDER BY datePaid " & sortOrder & ", account.dateAdded DESC"
		case "shipDate"
			orderBy = " ORDER BY shipDate " & sortOrder
		case "dateCancelled"
			orderBy = " ORDER BY dateCancelled " & sortOrder
		case else
			orderBy = " ORDER BY orderID DESC"' & sortOrder' DESC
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
			msgText = delText & " been cancelled <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "5"
			msgText = "Error determining the customers ID from the order ID.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "6"
			msgText = "There was an error determining the order you are looking for.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "7" ' orders_backorder
			msgText = "There was an error finding that order in the database.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "8" ' orders_backorder
			msgText = "There was an error finding the number of items to backorder.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "9" ' orders_backorder
			newOrderID = Request.QueryString("newOrderID")
			msgText = "The backorder has been created <font color='#009900'>successfully</font>.<br>The modified original order is listed here and the new <a href='" & frameName & "_edit.asp?orderID=" & newOrderID & "' class='linkMed'>order #" & newOrderID & "<a> has also been created.<br>&nbsp;"
		case "10" ' orders_dropship
			msgText = "There was an error locating that order or invoice in the database.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "11" ' orders_dropship_edit
			msgText = "No valid poID or orderID could be determined.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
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
'	pageInfoNewHtml = "<a href='customers_edit.asp?ID=0'><img src='../images/system/icon_system_customers_new.gif' width='18' height='18' border='0'></a>&nbsp;<a href='customers_edit.asp?ID=0' class='linkMed'>Add a new " & pageSingle & " by creating a new customer account first</a>"
	pageInfoNewHtml = "<img src='../images/system/icon_system_orders_new.gif' width='18' height='18' border='0'></a>&nbsp;Add a new " & pageSingle & " for a customer<a href='customers_edit.asp?ID=0' class='linkMed'></a>"
	pageInfoNewHtml = pageInfoNewHtml & "<br>&nbsp;&nbsp;<a href='customers.asp' class='linkMed'><img src='../images/system/icon_system_customers.gif' width='18' height='18' border='0'>&nbsp;Create " & pageSingle & " for an existing customer</a>"
	pageInfoNewHtml = pageInfoNewHtml & "<br>&nbsp;&nbsp;<a href='customers_edit.asp?ID=0' class='linkMed'><img src='../images/system/icon_system_customers_new.gif' width='18' height='18' border='0'>&nbsp;Create " & pageSingle & " for a new customer</a>"
	pageInfoNewHtml = ""
	
	pageInfoNewGLHtml = "<img src='../images/system/icon_system_orders_new.gif' width='18' height='18' border='0'></a>&nbsp;Add a new " & pageSingle & " for a group leader<a href='leaders_edit.asp?ID=0' class='linkMed'></a>"
	pageInfoNewGLHtml = pageInfoNewGLHtml & "<br>&nbsp;&nbsp;<a href='leaders.asp' class='linkMed'><img src='../images/system/icon_system_leaders.gif' width='18' height='18' border='0'>&nbsp;Create " & pageSingle & " for an existing group leader</a>"
	'pageInfoNewGLHtml = pageInfoNewGLHtml & "<br>&nbsp;&nbsp;<a href='leaders_edit.asp?ID=0' class='linkMed'><img src='../images/system/icon_system_leaders_new.gif' width='18' height='18' border='0'>&nbsp;Create " & pageSingle & " for a new group leader</a>"
	
'	pageInfoNewGLHtml = "<a href='leaders_edit.asp?ID=0'><img src='../images/system/icon_system_leaders_new.gif' width='18' height='18' border='0'></a>&nbsp;<a href='leaders_edit.asp?ID=0' class='linkMed'>Add a new " & pageSingle & " by creating a new group leader account first</a>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel='stylesheet' href='../styles.css' type='text/css'>

</head>

<body bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='60'><img src='../images/spacer.gif' width='60' height='1'></td><!--dateAdded  -->
    <td width='50'><img src='../images/spacer.gif' width='50' height='1'></td><!-- orderID -->
    <td width='20'><img src='../images/spacer.gif' width='20' height='1'></td><!-- edit icon -->
    <td width='20'><img src='../images/spacer.gif' width='20' height='1'></td><!-- display icon -->
    <td width='20'><img src='../images/spacer.gif' width='40' height='1'></td><!-- groupCode -->
    <td><img src='../images/spacer.gif' width='10' height='1'></td><!-- first / last name -->
    <td width='80'><img src='../images/spacer.gif' width='80' height='1'></td><!-- invoiceTotal -->
    <td width='60'><img src='../images/spacer.gif' width='60' height='1'></td><!-- datePaid  -->
    <td width='<%=tableWidth-570%>'><img src='../images/spacer.gif' width='<%=tableWidth-570%>' height='1'></td><!-- shipDate/Method -->
    <td width='60'><img src='../images/spacer.gif' width='60' height='1'></td><!-- cancelled -->
    <td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=pageTitle%></td>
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
    <td colspan='<%=colSpan%>'>
    <table class='fontMed' cellpadding='0' cellspacing='0' width='100%'>
	  <tr>
		<td><%=pageInfoNewGLHtml%><br><%=pageInfoNewHtml%></td>
		<td align='right'>Filter by:&nbsp;
		<select class='selectFieldFormat' name="searchFilter" onChange='document.filterForm.submit();'>
		  <option value=''>- Select an order type</option>
		  <option value="paidOrders"<%=paidOrdersSearch%>>Paid invoices</option>
		  <option value="unpaidOrders"<%=unpaidOrdersSearch%>>Unpaid invoices</option>
		  <option value="shippedOrders"<%=shippedOrdersSearch%>>Invoices (Shipped orders)</option>
		  <option value="unshippedOrders"<%=unshippedOrdersSearch%>>Orders (Unshipped)</option>
		  <option value="cancelledOrders"<%=cancelledOrdersSearch%>>Cancelled orders</option>
		  <option value="termsOrders"<%=termsOrdersSearch%>>All orders and invoices on terms</option>
		  <option value="termsOrdersUnpaid"<%=termsOrdersUnpaidSearch%>>Un-paid invoices on terms</option>
		  <option value="ccOrders"<%=ccOrdersSearch%>>Paid Credit Card invoices</option>
		  <option value="ppOrders"<%=ppOrdersSearch%>>Paid PayPal invoices</option>
		  <option value="cashOrders"<%=cashOrdersSearch%>>Paid Cash invoices</option>
		  <option value="checkOrders"<%=checkOrdersSearch%>>Paid Check invoices</option>
		  <option value=''>- Show all order types</option>
		</select>&nbsp;
		</td>
	  </tr>
	</table>
	</td>
  </tr>
</form>

  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  
<form method="post" action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">

<%
  	call displayMsg(msgText) ' ../ssi/functions_record_display
 
	set rsDB = Server.CreateObject("ADODB.Recordset")	
'	SQL = "SELECT orders.orderID, orders.ID, orders.orderTypeID, orders.dateAdded, orders.invoiceTotal, orders.itemsWholesaleTotal, orders.shipDate, orders.datePaid, orders.dateCancelled, orders.payMethodID, orders.shipCostTotal, orders.salesTax, account.firstName, account.lastName, account.email, shipping.shipMethod, shipping.colorCode FROM (orders LEFT JOIN account ON orders.ID=account.ID) LEFT JOIN shipping ON orders.shipMethodID = shipping.shipMethodID"
	SQL = "SELECT orders.orderID, orders.ID, orders.groupCode, orders.orderTypeID, orders.dateAdded, orders.invoiceTotal, orders.itemsWholesaleTotal, orders.shipDate, orders.datePaid, orders.dateCancelled, orders.payMethodID, orders.shipCostTotal, orders.salesTax, orders.termsID, account.firstName, account.lastName, account.email, shipping.shipMethod, shipping.colorCode, terms.termDays FROM ((records.orders LEFT JOIN records.account ON orders.ID=account.ID) LEFT JOIN records.shipping ON orders.shipMethodID = shipping.shipMethodID) LEFT JOIN records.terms ON orders.termsID=terms.termsID"
	SQL = SQL & SQLsearch & SQLfilter & orderBy
'	Response.Write("<br>SQL=" & SQL )
'	Response.flush
	rCount = 0
	rsDB.CursorLocation = 3
	rsDB.Open SQL, recordsConn, 1,1
	if not rsDB.BOF AND not rsDB.EOF then ' record(s) found
		rCount = rsDB.recordcount
		rfqTotal = 0
		salesTotal = 0
		receivedTotal = 0
'		++++++	Items per page display
		if rCount > session("recordsPerPage") then rsDB.Move(((pageNum-1) * session("recordsPerPage")))' position cursor
%>
		<tr class='tableHeading2'>
		  <td align='center' valign='bottom'><a href="javascript:sortColumn('dateAdded')" class='tableHeadingLink'>Date</a></td>
		  <td align='center' valign='bottom' height='18'><a href="javascript:sortColumn('orderID')" class='tableHeadingLink'>Invoice<br>/order#</a></td>
		  <td align='center' valign='bottom'>&nbsp;</td>
		  <td align='center' valign='bottom'>&nbsp;</td>
		  <td align='center' valign='bottom'><a href="javascript:sortColumn('groupCode')" class='tableHeadingLink'>Group<br>code</a></td>
		  <td align='left' valign='bottom'><a href="javascript:sortColumn('firstName')" class='tableHeadingLink'>First</a> / <a href="javascript:sortColumn('lastName')" class='tableHeadingLink'>last name</a></td>
		  <td align='center' valign='bottom'>&nbsp;<a href="javascript:sortColumn('invoiceTotal')" class='tableHeadingLink'>Amount</a></td>
		  <td align='center' valign='bottom'><a href="javascript:sortColumn('datePaid')" class='tableHeadingLink'>Date<br>paid</a></td>
		  <td align='center' valign='bottom'><a href="javascript:sortColumn('shipDate')" class='tableHeadingLink'>Ship<br>date</a></td>
		  <td align='center' valign='bottom'><a href="javascript:sortColumn('dateCancelled')" class='tableHeadingLink'>Cancelled</a></td>
		  <td>&nbsp;<!--helpIcon--></td>
		</tr>
<%
		call (hr) ' functions_record_display
		rowFormat = "tableFont"
		Do While Not rsDB.EOF
			ID = rsDB("ID")
			orderID = rsDB("orderID")
			
			dateAdded = setDateV2(rsDB("dateAdded"))
			
		'	addOrderLink = "<a href='orders_edit.asp?orderID=0&ID=" & ID & "'><img src='../images/system/icon_system_orders_new.gif' width='18' height='18' border='0' alt='New order'></a>"
			editOrderLink = "<a href='orders_edit.asp?orderID=" & orderID & "&ID=" & ID & "'><img src='../images/system/icon_system_orders_edit.gif' width='18' height='18' border='0' alt='New order'></a>"
			
			groupCode = rsDB("groupCode")
			editGroupLink = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='tableLink'>" & groupCode & "</a>"
			if isNull(rsDB("groupCode")) or rsDB("groupCode") = "" then editGroupLink = "<font color='#990000'><b>N/A</b></font>"
			invoiceTotal = rsDB("invoiceTotal")
			if not isNull(invoiceTotal) then invoiceTotal = CDbl(invoiceTotal)
			if not isNumeric(invoiceTotal) then invoiceTotal = 0
			invoiceTotalText = currencyTest(invoiceTotal)' ../ssi/functions_extras
			
			orderTypeID = rsDB("orderTypeID")
			if orderTypeID = 0 then invoiceTotalText = "<font color='#cc9933'>" & invoiceTotalText & "</font>"
		'	if orderTypeID = 4 or orderTypeID = 6 or orderTypeID = 8 then invoiceTotalText = "<font color='#cc9933'>" & invoiceTotalText & "</font>"
		'	if orderTypeID = 2 then ' rfq
		'		invoiceTotalText = "<font color='#aaaaaa'>" & invoiceTotalText & "</font>"
		'		if isNull(rsDB("dateCancelled")) and isNumeric(invoiceTotal) then rfqTotal = rfqTotal + invoiceTotal
		'	end if

			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			fullName = firstName & "&nbsp;" & lastName
			if sortBy = "lastName" then fullName = lastName & ", " & firstName
			if len(fullName) > 38 then fullName = left(fullName,37) & ".."
		'	fullNameLink = "<a href='customers_edit.asp?ID=" & ID & "' class='tableLink'>" & fullName & "</a>"
			fullNameLink = "<a href='leaders_edit.asp?ID=" & ID & "' class='tableLink'>" & fullName & "</a>"
			orderIDLink = "<a href='orders_edit.asp?ID=" & ID & "&orderID=" & orderID & "' class='tableLink'>" & orderID & "</a>"
			
			datePaid = rsDB("datePaid")
			if isDate(datePaid) then
				payMethodID = rsDB("payMethodID")
				payMethodText = getPaymentText(payMethodID) ' functions_formatting
				datePaidText = "<font color='#009900'>" & setDateV2(datePaid) & "</font><br>" & payMethodText

				if isNull(rsDB("dateCancelled")) then ' RFQ's are never marked as paid
					receivedTotal = receivedTotal + invoiceTotal
				end if

				else
			'		datePaidText = "<a href='javascript:paid(" & orderID & ")' class='payLink'>Pay</a>"
					datePaidText = "<a href=""javascript:openPopupWindow('orders_pay.asp?orderID=" & orderID & "',520,320);"" class='payLink'>Pay</a>"
			end if

		'	if orderTypeID = 2 and isNumeric(invoiceTotal) then rfqTotal = rfqTotal + invoiceTotal

			shipDate = rsDB("shipDate")
			if isDate(shipDate) then
				shipMethod = addSpace(rsDB("shipMethod"))' ../ssi/functions_record_display - &nbsp;
				shipText = setDateV2(shipDate) & "&nbsp;<br>" & shipMethod
				colorCode = rsDB("colorCode")
				if not isNull(colorCode) then shipText = "<font color='#" & colorCode & "'>" & shipText & "</font>"
			
				else
					shipText = "<a href='orders_ship.asp?orderID=" & orderID & "' class='payLink'>Ship</a>"
			end if
			
	'		if orderTypeID = 2 then
	'			datePaidText = "<font color='#aaaaaa'>RFQ</font>"
	'			shipText = "&nbsp;"
	'		end if
			
			dateCancelledLink = addSpace(rsDB("dateCancelled"))' ../ssi/functions_record_display - &nbsp;
			if dateCancelledLink <> "&nbsp;" then' order was cancelled
				dateCancelledLink = "<font color='#990000'>" & setDateV2(rsDB("dateCancelled")) & "</font>"
				if not isDate(datePaid) then datePaidText = "&nbsp;"
				if not isDate(shipDate) then shipText = "&nbsp;"
				invoiceTotalText = "<strike>" & invoiceTotalText & "</strike>"
				itemsWholesaleTotal = "<strike>" & itemsWholesaleTotal & "</strike>"
				delLink = "&nbsp;"
				else
					salesTotal = salesTotal + invoiceTotal
'					Are there terms for this order?
					if rsDB("termsID") <> "" and not isNull(rsDB("termsID")) and not isNull(shipDate) and isNull(datePaid) then
						termDays = rsDB("termDays")
						if isNull(termDays) or termDays = "" then termDays = 0
						if date() => dateSerial(year(shipDate),month(shipDate),day(shipDate) + termDays) then ' and not isDate(datePaid) then
							dateCancelledLink = "<font color='#FF3300'><b>Past Due</b></font>"
						end if
					end if
			end if
			
			previewLink = "<a href='orders_display.asp?orderID=" & orderID & "' class='tableLink'><img src='../images/system/icon_system_orders_display.gif' width='18' height='18' border='0'></a>"
		
			delLink = "<a href='javascript:addDel(" & orderID & ")' onMouseOver='delHov(" & orderID & ")' onMouseOut='delOut(" & orderID & ")'><img src='../images/system/icon_delete.gif' name='del" & orderID & "' width='20' height='20' border='0' alt='Select this " & pageSingle & " to be cancelled'></a>"
			if not session("adminAccess") then delLink = "&nbsp;"
			if isDate(shipDate) or isDate(rsDB("dateCancelled")) then delLink = "&nbsp;"
								
			Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
			Response.Write("<td align='right'>" & dateAdded & "&nbsp;</td>" & chr(10))
			Response.Write("<td align='right' height='22'>" & orderIDLink & "&nbsp;&nbsp;</td>" & chr(10))
			Response.Write("<td>" & editOrderLink & "</td>" & chr(10))
			Response.Write("<td>" & previewLink & "</td>" & chr(10))
			Response.Write("<td align='center'>" & editGroupLink & "</td>" & chr(10))
			Response.Write("<td>" & fullNameLink & "</td>" & chr(10))
			Response.Write("<td align='right'>" & invoiceTotalText & "&nbsp;</td>" & chr(10))
			Response.Write("<td align='center'>" & datePaidText & "</td>" & chr(10))
			Response.Write("<td align='center'>" & shipText & "</td>" & chr(10))
			Response.Write("<td align='center'>" & dateCancelledLink & "</td>" & chr(10))
			Response.Write("<td><input type='hidden' name='box" & orderID & "' value='false'>" & delLink & "</td>" & chr(10))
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

	if rCount > 0 then
%>
		<tr class='tableFont'>
			<td colspan='<%=colSpan-5%>' align='right'>Totals:&nbsp;</td>
			<td colspan='1' align='right'><%=formatCurrency(salesTotal,2,-1,0)%>&nbsp;</td>
			<td colspan='3' align='left'>&nbsp;</td>
			<td>&nbsp;</td>
		</tr>
<%
		if rfqTotal > 0 then
%>
		  <tr class='tableFont'>
			<td colspan='<%=colSpan-5%>' align='right'><font color='#aaaaaa'>Request For Quotes:</font>&nbsp;</td>
			<td align='right'><font color='#aaaaaa'><%=currencyTest(rfqTotal)%></font>&nbsp;</td>
			<td colspan='3' align='left'>&nbsp;</td>
			<td>&nbsp;</td>
		</tr>
<%
		end if

		call hr()' ../ssi/functions_record_display		
	end if
%>

</table>
</center></div>

<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
<%
	colSpan = 1	
	call showRecordCount(rCount,pageSingle,pageMultiple,rCountText & filterText,allRecords,frameName)' ../ssi/functions_record_display  6/11/2002
	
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
	  <input type='hidden' name='sortBy' value='<%=sortBy%>'>
	  <input type='hidden' name='lowHigh' value='<%=lowHigh%>'>Search:&nbsp;
	    <select class='selectFieldFormat' name='searchField' onChange='document.searchForm.searchText.focus();'>
		  <option value='select'>- Select a field</option>
		  <option value='orderID'<%=orderIDSearch%>>Order/invoice#</option>
		  <option value='groupCode'<%=groupCodeSearch%>>Group code</option>
		  <option value='fullName'<%=fullNameSearch%>>Customer name</option>
		  <option value='invoiceTotal'<%=invoiceTotalSearch%>>Order/invoice amount</option>
		  <option value='datePaid'<%=datePaidSearch%>>Date paid</option>
		  <option value='shipDate'<%=shipDateSearch%>>Ship date</option>
		  <option value='dateAdded'<%=dateAddedSearch%>>Order/invoice date</option>
		  <option value='year'<%=yearSearch%>>Order/invoice year</option>
		  <option value='monthYear'<%=monthYearSearch%>>Order/invoice month/year</option>
		</select>&nbsp;for:&nbsp;<input class='searchTextFormat' name='searchText' size='12' value='<%=session("searchText")%>'>&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:document.searchForm.submit();' class='linkMed'>Do the search</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr>
	<td>Filter by:&nbsp;
	    <select class='selectFieldFormat' name="searchFilter" onChange='document.searchForm.submit();'>
		  <option value=''>- Select an order type</option>
		  <option value="paidOrders"<%=paidOrdersSearch%>>Paid invoices</option>
		  <option value="unpaidOrders"<%=unpaidOrdersSearch%>>Unpaid invoices</option>
		  <option value="shippedOrders"<%=shippedOrdersSearch%>>Invoices (Shipped orders)</option>
		  <option value="unshippedOrders"<%=unshippedOrdersSearch%>>Orders (Unshipped)</option>
		  <option value="cancelledOrders"<%=cancelledOrdersSearch%>>Cancelled orders</option>
		  <option value="termsOrders"<%=termsOrdersSearch%>>All orders and invoices on terms</option>
		  <option value="termsOrdersUnpaid"<%=termsOrdersUnpaidSearch%>>Un-paid invoices on terms</option>
		  <option value="ccOrders"<%=ccOrdersSearch%>>Paid Credit Card invoices</option>
		  <option value="ppOrders"<%=ppOrdersSearch%>>Paid PayPal invoices</option>
		  <option value="cashOrders"<%=cashOrdersSearch%>>Paid Cash invoices</option>
		  <option value="checkOrders"<%=checkOrdersSearch%>>Paid Check invoices</option>
		  <option value=''>- Show all order types</option>
		</select>
	  </form></td>
	</tr>
</table>
</center></div>

<%	if session("adminAccess") then
	colSpan = 4
%>
&nbsp;

<div align='center'><center>
<table class='tableStyle2a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr class='tableHeading2'>
	<td colspan='<%=colSpan%>' height='18'>Order information:&nbsp;</td>
  </tr>
<%
	call (hr) ' functions_record_display
%>
  <tr>
	<td align='right'>Payments received listed on this page:&nbsp;</td>
	<td align='right'><%=currencyTest(receivedTotal)%></td>
	<td align='left'>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr>
	  <td align='right'>Accounts receivable:&nbsp;</td>
	  <td align='right'>+ <u><%=currencyTest(salesTotal-receivedTotal)%></u></td>
	  <td align='left'>&nbsp;</td>
	  <td>&nbsp;</td>
	</tr>
	<tr>
	  <td align='right'>Total:&nbsp;</td>
	  <td align='right'>= <%=currencyTest(salesTotal)%></td>
	  <td align='left'>&nbsp;</td>
	  <td>&nbsp;</td>
	</tr>
<%
	if rfqTotal > 0 then
%>
	  <tr>
		<td align='right'>Request For Quotes listed on this page:&nbsp;</td>
		<td align='right'><%=currencyTest(rfqTotal)%></td>
		<td align='left'>&nbsp;</td>
		<td>&nbsp;</td>
	  </tr>
<%
	end if
%>
</table>
</center></div>

<%		end if	%>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
