<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	menuName = "cart"
	
	if session("cartItem") = 0 then Response.Redirect("cart_display.asp") ' no items in cart
	
%>

<!--#include virtual="/ssi/functions_formatting.asp"-->

<%
'	These ssi's called by ssi/cart_invoice.asp:
'	<!--#include virtual='/ssi/dbconn.asp'-->
'	<!--#include virtual='/ssi/functions_products.asp'-->
'	<!--#include virtual='/ssi/functions_accounts.asp'-->
 
'	The order is saved before credit card info is processed

'	+++++	Define page vars
	orderID = 0
	adjAmount = 0
	adjText = null
	
	ID = session("memberID") ' account.ID
	if isNull(ID) or ID = "" or not isNumeric(ID) then Response.Redirect("cart_error.asp?eCode=5")
	
	if session("orderSaved") then Response.Redirect("cart_error.asp?eCode=15&data=" & ID)
	
	invoiceTableWidth = 680
					
%>
	<!--#include virtual="/ssi/cart_invoice.asp"-->
<%
'	accountType = getAccountType(ID) ' functions_accounts
	accountType = session("accountType")
	if isNull(accountType) or accountType = "" or not isNumeric(accountType) then accountType = 1 ' customer by default
	
	orderTypeID = session("orderTypeID")
	if isNull(orderTypeID) or orderTypeID = "" or not isNumeric(orderTypeID) then orderTypeID = 0 ' 0=web customers rate by default
	
	saveMethod = Request.QueryString("m")
	select case saveMethod
		case "1" 'check or Money order
			payMethodID = 1 ' Check / Money order
			paymentFormMethod = "cart_pay_by_check.asp"
		case "2" ' paypal
			payMethodID = 2 ' PayPal
			paymentFormMethod = "cart_pay_by_paypal.asp"
		case "3" ' cc
			payMethodID = 3 ' Credit card
			paymentFormMethod = "cart_pay_by_cc.asp" ' local test web
			if session("onWeb") then paymentFormMethod = "https://www2551.ssldomain.com/" & replace(application("domainName"),".com","") & "/" & application("cartFolder") & "/cart_pay_by_cc.asp"
'		cash and other methods not allowed to web customers
'		case "4"
'			payMethodID = 4 ' Cash
'		case "5"
'			payMethodID = 5 ' Other

		case else
			payMethodID = 0 ' N/A
			Response.Redirect("cart_error.asp?eCode=6&data=" & saveMethod)' error
	end select
	
	Set rsDB = Server.CreateObject("ADODB.Recordset")

'	Check for shipping discount
'	Done by cart_invoice

'	Does a shipping discount apply?
'	Done by cart_invoice
	
'	Does a shipping discount for UPS ground apply?
'	Done by cart_invoice
	
'	Check for site-wide sale - If new order only
'	Done by cart_invoice

'	Find default account Terms setting
	termsID = null
	rsDB.Open "SELECT accountInfo.termsID FROM accountInfo WHERE ID=" & ID, recordsConn,1,1
	if not rsDB.bof and not rsDB.eof then termsID = rsDB("termsID")
	rsDB.close
	if not isNumeric(termsID) or termsID = "" then termsID = null

'	+++++	Add a new record to the orders DB and save info
	rsDB.CursorLocation = 3
	rsDB.Open "orders", recordsConn ,1 ,3 ' to orders table
	rsDB.Addnew ' vars set by ssi/cart_invoice

	rsDB("ID") = ID ' account.ID
	rsDB("timeAdded") = Time()
	rsDB("dateAdded") = Date()
	rsDB("dateUpdated") = Date()
	
'	rsDB("accountType") = accountType
	rsDB("orderTypeID") = orderTypeID
			
	rsDB("invoiceTotal") = checkNull(invoiceTotal,"num") ' created by ../ssi/cart_invoice.asp
	rsDB("subTotal") = checkNull(subTotal,"num")
	rsDB("itemsWholesaleTotal") = checkNull(itemsWholesaleTotal,"num")
	rsDB("shipCostTotal") = checkNull(shipCostTotal,"num")
	rsDB("salesTax") = checkNull(salesTax,"num")
	rsDB("shipWeight") = checkNull(shipWeight,"longInt")' grams
	
	rsDB("shipMethodID") = checkNull(shipMethodID,"num")
	rsDB("poNum") = checkNull(poNum,15)
	
	rsDB("adjAmount") = checkNull(adjAmount,"num") ' set if a shipping discout applies
	rsDB("adjText") = checkNull(adjText,100) ' set if a shipping discount applies

	rsDB("discountPercent") = checkNull(discountPercent,"num")' set by checkForDiscount()
	rsDB("discountName") = checkNull(discountName,100)' set by checkForDiscount()

	rsDB("orderMethodID") = 1 ' website
	rsDB("checkNum") = checkNull(Request.Form("checkNum"),15)
	
	rsDB("payMethodID") = payMethodID
	rsDB("termsID") = termsID ' add terms from account setting to order
	
	rsDB.Update
	orderID = rsDB("orderID") ' get new order number (Will be invoice #)
	rsDB.Close
	
'	comments stored in their own table
	call saveComments(orderID,comments) ' ssi/functions_formatting
	
	for counter = 1 to session("cartItem")
		itemName = null ' retreive item names
		shipCost = null
		itemWholesaleCost = null
		itemStock = null
	'	rsDB.Open "SELECT items.proPrice, items.itemNum, items.itemName, items.itemRetailPrice, items.itemWholesaleCost, items.clearanceItem, items.clearancePrice, items.shipCost, items.itemWeight, items.itemStock, items.qtySold FROM items WHERE itemID=" & session("itemID" & counter ), productsConn , 1,3
	'	rsDB.Open "SELECT items.itemNum, items.itemName, items.itemWholesaleCost, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.itemPrice6, items.clearancePrice, items.clearanceItem, items.shipCost, items.itemWeight, items.itemStock, items.qtySold FROM items WHERE itemID=" & session("itemID" & counter ), productsConn,1,3
		rsDB.Open "SELECT items.itemNum, items.itemName, items.itemWholesaleCost, items.clearancePrice, items.clearanceItem, items.shipCost, items.itemWeight, items.itemStock, items.qtySold FROM items WHERE itemID=" & session("itemID" & counter ), productsConn,1,3
			if not rsDB.BOF and not rsDB.EOF then
			itemName = rsDB("itemName")
		
			shipCost = rsDB("shipCost")
			itemWeight = rsDB("itemWeight")' grams
			itemWholesaleCost = rsDB("itemWholesaleCost")

'			+++++	Get item price - check if item is on clearance
	'		itemPrice = getPrice(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))'  ../ssi/functions_products 
	'		itemPrice = rsDB("itemRetailPrice") 
			itemPrice = session("itemPrice" & counter )
	
			if rsDB("clearanceItem") then
				itemPrice = rsDB("clearancePrice")
				itemName = rsDB("itemName") & " (On sale)"
			end if
			
'			+++++	Remove items from stock
			if application("stockSystem") <> "noTrack" then
				itemStock = rsDB("itemStock") - session("itemQ" & counter )
				rsDB("itemStock") = itemStock
			end if

'			+++++	Increase qtySold tracking count
			qtySold = rsDB("qtySold") + checkNull(session("itemQ" & counter ),"int")
			rsDB("qtySold") = qtySold
			
			rsDB.Update
			rsDB.close
			
			rsDB.Open "orderDetails", recordsConn, 1, 3 ' save to orderDetails table
			rsDB.AddNew
			rsDB("orderID") = orderID
			rsDB("itemID") = checkNull(session("itemID" & counter ),"int")
			rsDB("itemName") = checkNull(itemName,50)
			rsDB("itemQuantity") = checkNull(session("itemQ" & counter ),"int")
			rsDB("itemPrice") = checkNull(itemPrice,"num")
			rsDB("itemWholesaleCost") = checkNull(itemWholesaleCost,"num")
			rsDB("shipCost") = checkNull(shipCost,"num")
			rsDB("itemWeight") = checkNull(itemWeight,"longInt")' grams
			rsDB.Update
			rsDB.Close
			else
				rsDB.close
		end if
	next
	
	set rsDB = Nothing
	
	session("orderSaved") = true ' set to not allow duplicate orders.  Cart_order_confirm.asp resets
	
	if saveMethod <> "6" then ' not an RFQ - track order
'	++++++++++++++++++++++++++++++++++++++++++++++++++++
'	++++++++  stats web counter component    +++++++++++
'	++++++++ order counter +++++++++++
'	+++++++ stats tracker ver 3.0 : 7/15/2005

	statsPath = Server.MapPath("/_private/stats.mdb")
'	statsConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & statsPath & ";"
		
	Set rsDB = Server.CreateObject("ADODB.Recordset")
	Set rsDB2 = Server.CreateObject("ADODB.Recordset")
					
'	+++++++++++ Save stats request info to stats.mdb  +++++++++++++
	SQL = "SELECT stats.* FROM stats WHERE ID=1"

	rsDB.Open SQL,statsConn,1,3' statsConn in ssi/dbconn.asp
	if not rsDB.BOF and not rsDB.EOF then
		currentDate = rsDB("currentDate")
		
		rsDB("totalRecord1") = rsDB("totalRecord1") + 1
'		Update proform count also
'		if session("proForm") then rsDB("totalRecord2") = rsDB("totalRecord2") + 1
					
		rsDB.Update
						
		SQL = "SELECT monthlyData.record1,monthlyData.record2 FROM monthlyData WHERE statDate='" &  year(currentDate) & "-" & month(currentDate) & "-01'"
		rsDB2.Open SQL,statsConn,1,3
		if not rsDB2.BOF and not rsDB2.EOF then
			record1 = rsDB2("record1")
			if not isNumeric(record1) then record1 = 0
			rsDB2("record1") = record1 + 1

'			Update proform count also
'			if session("proForm") then 
'				record2 = rsDB2("record2")
'				if not isNumeric(record2) then record2 = 0
'				rsDB2("record2") = record2 + 1
'			end if
						
			rsDB2.Update
		end if
		rsDB2.Close
		Set rsDB2 = Nothing
	end if
	rsDB.Close
	Set rsDB = nothing
			
'	++++++++ end stats web counter component +++++++++++
'	++++++++++++++++++++++++++++++++++++++++++++++++++++
	end if
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" type="text/css" href="../styles.css">

</head>

<body onLoad='document.passThroughForm.submit();'>

<div align="center"><center>
<table align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
<form method='post' action='<%=paymentFormMethod%>' name='passThroughForm' id='passThroughForm'>
<input type='hidden' name='orderID' value='<%=orderID%>'>
<input type='hidden' name='payMethodID' value='<%=payMethodID%>'>
<input type='hidden' name='task' value='update'>
  <tr> 
	<td align='center'><noscript><input type='submit' class='submit' value='Click here to proceed' id='submit1' name='submit1'></noscript></td>
  </tr>
</table>
</center></div>
  
</body>
</html>

