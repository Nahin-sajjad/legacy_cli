<%
'	ver 5.1 2/26/2006, 2/10/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_products.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_accounts.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "order"
	frameName = "orders"
	tableWidth = 600
	colSpan = 7
	
	pageTitle = "Order Management"
	extraTitle = "Order "
	
	Set rsDB = Server.CreateObject("ADODB.Recordset")	
	
	task = Request.QueryString("task")
	if task = "updateShip" then onLoad = "document.editForm.dateCancelled.focus();"

	orderID = Request.QueryString("orderID")
	if orderID = "" or not isNumeric(orderID) then Response.Redirect( frameName & ".asp?msgCode=1&search=hold")' not a valid orderID#
	orderID = cInt(orderID)
	
'	if orderID = 0 then account.ID is required 
	ID = getAccountID(orderID) ' functions_accounts - null if none
	if orderID = 0 then ID = Request.QueryString("ID")
	if isNull(ID) or ID = 0 or ID = "" then Response.Redirect( frameName & ".asp?msgCode=5&search=hold")' no customer found from the orderID
'	session("memberID") = ID
'	Response.Write("<br>session(memberID)=" & session("memberID") )

	accountType = getAccountType(ID) ' functions_accounts
	session("memberName") = getMemberName(ID) ' functions_accounts
	shipState = getShipState(ID) ' functions_accounts
	shipCountry = getShipCountry(ID) ' functions_accounts
		
'	Check for shipping discount
	shipDisplayDiscount = false
	shipDiscountPercent = 0
	shipDiscountName = ""
	colorCode = ""
	shipDiscountThreshold = 0
	activeRetail = false
	activePro = false
'	call checkForShippingDiscount() ' ../ssi/functions_accounts

'	Check for site-wide sale in progress
	siteWideSaleInProgressText = ""
	displayDiscount = false
	discountPercent = 0
	discountName = ""
	colorCode = ""
'	call checkForDiscount() '  ../ssi/functions_accounts
'	if discountPercent > 0 then siteWideSaleInProgressText = "%" & discountPercent*100 & " off site-wide sale in progress"

	orderMethodCount = 7 ' use in admin/orders_display, admin/orders_edit, and store/account_order_display.asp
	dim orderMethods(7)
	orderMethods(0) = "N/A"
	orderMethods(1) = "Website"
	orderMethods(2) = "Phone"
	orderMethods(3) = "Fax"
	orderMethods(4) = "In person"
	orderMethods(5) = "Other method"
	orderMethods(6) = "Email"
	orderMethods(7) = "ASI Admin"
	
'	Add order items to cart session vars
'	session("itemID" & c )
'	session("itemNum" & c )
'	session("itemName" & c )
'	session("itemQ" & c )
'	session("itemPrice" & c )

'	1) First time to page look for order in the database, then cart session vars
'	2) Verify or Save re-loads the cart session vars from the form fields
'	3) Verify or Save also re-loads all the other form fields
		
	asiInOrder = 0 ' used for double ASI/OASI check
	oasiInOrder = 0 ' used for double ASI/OASI check
	dim entryItems()
	redim entryItems(application("cartSize"),3)' 0=itemID,1=itemNum,2=itemName,3=itemQty
	if task = "verify" or task = "saveOrder" then ' load cart session vars from form fields
		allDigitalOrder = true ' default to start with
		for c = 1 to application("cartSize")
			session("itemID" & c ) = Request.Form("itemID" & c)' set up to use getInvoiceTotals
			session("itemNum" & c ) = Request.Form("itemNum" & c)
			session("itemName" & c ) = Request.Form("itemName" & c)
			session("itemQ" & c ) = checkNull(Request.Form("itemQty" & c),"num")
			session("itemPrice" & c ) = checkNull(Request.Form("itemPrice" & c),"num")
			
			if session("itemNum" & c ) <> "" and session("itemID" & c ) = "" then ' item num manually entered
				rsDB.open "SELECT items.itemID, items.itemName, items.itemRetailPrice, items.clearanceItem, items.clearancePrice, items.proPrice FROM items WHERE itemNum='" & session("itemNum" & c ) & "'", productsConn,0,1
				if not rsDB.EOF and not rsDB.BOF then' find product from itemNum
					session("itemID" & c ) = rsDB("itemID")
					session("itemName" & c ) = rsDB("itemName")
					session("itemPrice" & c ) = getPrice(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))'  ../ssi/functions_products
					if isNull(session("itemQ" & c )) or session("itemQ" & c ) = "0" or session("itemQ" & c ) = "" then session("itemQ" & c ) = 1' quantity
					else ' no product found - set fields to default
						session("itemNum" & c ) = ""
						session("itemName" & c ) = ""
						session("itemQ" & c ) = "0"
						session("itemPrice" & c ) = "0"
				end if
				rsDB.close
			end if
			
'			Check for a zero entered as a quantity - delete item from order	if 0		
			if session("itemQ" & c ) = 0 and session("itemID" & c ) <> "" then ' remove item from order
'				item already saved in an order?  Remove it from the db if so
				rsDB.open "SELECT orderDetails.itemQuantity FROM orderDetails WHERE orderID=" & orderID & " AND itemID=" & session("itemID" & c ), recordsConn,0,1
				if not rsDB.BOF and not rsDB.EOF then ' item found
					itemQuantity = rsDB("itemQuantity")
					rsDB.close
					
					SQL = "DELETE FROM orderDetails WHERE orderID=" & orderID & " AND itemID=" & session("itemID" & c )
					rsDB.Open SQL, recordsConn, 0 , 1' remove item from orderDetails table

'					add item back to stock if needed
					if application("stockSystem") <> "noTrack" then
						rsDB.Open "SELECT items.itemStock FROM items WHERE itemID=" & session("itemID" & c ), productsConn , 1,3
						if not rsDB.BOF and not rsDB.EOF then
							itemStock = rsDB("itemStock") + itemQuantity
							rsDB("itemStock") = itemStock
							rsDB.Update
						end if
						rsDB.close
					end if
				
					else
						rsDB.close
				end if
				
'				clear cart session vars to remove item from cart				
				session("itemID" & c ) = ""
				session("itemNum" & c ) = ""
				session("itemName" & c ) = ""
				session("itemQ" & c ) = "0"
				session("itemPrice" & c ) = "0"
			end if
			
			if session("itemID" & c ) = "1" then asiInOrder = c ' flag ASI's in this order
			if session("itemID" & c ) = "2" then oasiInOrder = c ' flag OASI's in this order
			
			if session("itemID" & c ) <> "" then ' check for digital medium item
		'		Response.Write("<br>allDigitalOrder=" & allDigitalOrder )
				rsDB.open "SELECT items.digitalMedium FROM items WHERE itemID=" & session("itemID" & c ), productsConn,0,1
				if not rsDB.BOF and not rsDB.EOF then ' item found
					if not rsDB("digitalMedium") then allDigitalOrder = false ' A physical item in order
				end if
				rsDB.close
			end if
		next

'		Look for Double instruments (ASI's and OASI's)
		doubleUsers = 0 ' default
		asiUsers = session("itemQ" & asiInOrder )
		oasiUsers = session("itemQ" & oasiInOrder )
		
		if asiInOrder > 0 and oasiInOrder > 0 then ' Isolate and convert
			if asiUsers > oasiUsers then ' More ASI's
				doubleUsers = oasiUsers ' number of OASI's
				oasiUsers = 0 ' count moved to doubleUsers
				asiUsers = asiUsers - doubleUsers ' Are there extra ASI's being requested? Example: 15 ASI's and 10 OASI's
				else ' more OASI's
					doubleUsers = asiUsers ' number of ASI's
					asiUsers = 0 ' count moved to doubleUsers
					oasiUsers = oasiUsers - doubleUsers ' Are there extra OASI's being requested? Example: 10 ASI's and 15 OASI's
			end if
'			Update cart info
		'	if asiUsers = 0 then ' clear cart entry
		'		session("itemID" & asiInOrder ) = ""
		'		session("itemNum" & asiInOrder ) = ""
		'		session("itemName" & asiInOrder ) = ""
		'		session("itemPrice" & asiInOrder ) = "0"
		'	end if
			
		'	if oasiUsers = 0 then ' clear cart entry
		'		session("itemID" & oasiInOrder ) = ""
		'		session("itemNum" & oasiInOrder ) = ""
		'		session("itemName" & oasiInOrder ) = ""
		'		session("itemPrice" & oasiInOrder ) = "0"
		'	end if
			
		'	session("itemQ" & asiInOrder ) = asiUsers
		'	session("itemQ" & oasiInOrder ) = oasiUsers
		
'			Add new double to cart
		'	session("itemID" & asiInOrder ) = "3"
		'	session("itemNum" & asiInOrder ) = "13RO"
		'	session("itemName" & asiInOrder ) = "Double"
		'	session("itemPrice" & asiInOrder ) = "0"		
		'	session("itemQ" & asiInOrder ) = doubleUsers
'			countUsers = asiUsers + oasiUsers + doubleUsers + assetUsers
		end if
		
		orderType = checkNull(Request.Form("orderType"),"int")
		groupCode = checkNull(Request.Form("groupCode"),"int")
		
'		get shipping info
		shipDate = checkNull(Request.Form("shipDate"),"date")		
		shipMethodID = checkNull(Request.Form("shipMethodID"),"num")
		
		if shipMethodID = 6 and isNull(shipDate) then shipDate = date() ' picked up in person / no ship date entered
		
		shipNum = checkNull(Request.Form("shipNum"),20)' tracking #
		
		poNum = checkNull(Request.Form("poNum"),15)
	'	if isNull(poNum) then poNum = "none"
		orderMethodID = checkNull(Request.Form("orderMethodID"),"int")
		comments = checkNull(Request.Form("comments"),250)
		checkNum = checkNull(Request.Form("checkNum"),15)
		
'		discountPercent = checkNull(Request.Form("discountPercent"),"num")
'		if isNull(discountPercent) or discountPercent = 0 then ' do not divide by zero
			discountPercent = 0
'			else
'				discountPercent = discountPercent / 100 ' 25 entered on form should become .25
'		end if
'		discountName = checkNull(Request.Form("discountName"),100)
	
		adjAmount = checkNull(Request.Form("adjAmount"),"num")
		adjText = checkNull(Request.Form("adjText"),100)

'		Payment info		
		datePaid = checkNull(Request.Form("datePaid"),"date")
		payMethodID = checkNull(Request.Form("payMethodID"),"num")
		termsID = checkNull(Request.Form("termsID"),"int")
		
		appCode = checkNull(Request.Form("appCode"),20)
		transactionID = checkNull(Request.Form("transactionID"),10)
		if isNull(datePaid) then ' date forgot to be entered - add it
			if appCode <> "0" and appCode <> "" and not isNull(appCode) then datePaid = date()
			if transactionID <> "0" and transactionID <> "" and not isNull(transactionID) then datePaid = date()			
		end if
		originalDateCancelled = checkNull(Request.Form("originalDateCancelled"),"date")
		dateCancelled = checkNull(Request.Form("dateCancelled"),"date")
		
'		un-cancel order: subtract items from stock
'		products.mdb>items.qtySold not effected.  Update qtySold when order is deleted
		if isDate(originalDateCancelled) and not isDate(dateCancelled) then
			for c = 1 to application("cartSize")
				if session("itemID" & c ) <> "" and isNumeric(session("itemID" & c )) then
					rsDB.Open "SELECT itemStock FROM items WHERE itemID=" & session("itemID" & c ), productsConn , 1, 3
					if not rsDB.BOF and not rsDB.EOF then
						itemStock = rsDB("itemStock") - session("itemQ" & c )' remove order quantity from database
						rsDB("itemStock") = itemStock
						rsDB.Update
					end if
					rsDB.close
				end if
			next			
		end if

'		cancel order: return items to stock	
'		products.mdb>items.qtySold not effected.  Update qtySold when order is deleted
		if isNull(originalDateCancelled) and not isNull(dateCancelled) then
			for c = 1 to application("cartSize")
				if session("itemID" & c ) <> "" and isNumeric(session("itemID" & c )) then
					rsDB.Open "SELECT itemStock FROM items WHERE itemID=" & session("itemID" & c ), productsConn , 1, 3
					if not rsDB.BOF and not rsDB.EOF then
						itemStock = rsDB("itemStock") + session("itemQ" & c )' add quantity from order back into database
						rsDB("itemStock") = itemStock
						rsDB.Update
					end if
					rsDB.close
				end if
			next			
		end if

		dateAdded = checkNull(Request.Form("dateAdded"),"date")
		dateUpdated = checkNull(Request.Form("dateUpdated"),"date")

		else ' first time to edit order page
			for c = 1 to application("cartSize") ' clear cart session vars
				session("itemID" & c ) = ""
				session("itemNum" & c ) = ""
				session("itemName" & c ) = ""
				session("itemQ" & c ) = 0
				session("itemPrice" & c ) = 0
			next
					
			if orderID > 0 then ' if this is an existing order, load order info
				rsDB.open "SELECT orders.* FROM orders WHERE orderID=" & orderID, recordsConn,0,1
				if not rsDB.BOF and not rsDB.EOF then ' load order info from database
					orderType = rsDB("orderType")
					groupCode = rsDB("groupCode")
					allDigitalOrder = rsDB("allDigitalOrder")
					
					shipDate = rsDB("shipDate")
					shipMethodID = rsDB("shipMethodID")
					shipNum = rsDB("shipNum")
									
					poNum = rsDB("poNum")
		'			if isNull(poNum) then poNum = "" ' "none"
					
					orderMethodID = rsDB("orderMethodID")
			'		comments = rsDB("comments")
					checkNum = rsDB("checkNum")
					
					adjAmount = rsDB("adjAmount")
					adjText = rsDB("adjText")
					
			'		discountPercent = rsDB("discountPercent") ' load discount saved in db
			'		discountName = rsDB("discountName")
					
					datePaid = rsDB("datePaid")
					payMethodID = rsDB("payMethodID")
					termsID = rsDB("termsID")
					
					appCode = rsDB("appCode")
					transactionID = rsDB("transactionID")
					
					dateCancelled = rsDB("dateCancelled")
					originalDateCancelled = dateCancelled
					
					dateAdded = rsDB("dateAdded")
					dateUpdated = rsDB("dateUpdated")
				end if
				rsDB.close
					
'				comments stored in their own table
				comments = getComments(orderID) ' ssi/functions_extras
			
				cartCount = 0
				rsDB.open "SELECT orderDetails.* FROM orderDetails WHERE orderID=" & orderID, recordsConn,0,1
				do while not rsDB.EOF' load cart array from database
					cartCount = cartCount + 1
					session("itemID" & cartCount ) = rsDB("itemID")
					session("itemNum" & cartCount ) = getItemNum(rsDB("itemID"))
					session("itemName" & cartCount ) = rsDB("itemName")
					session("itemQ" & cartCount ) = rsDB("itemQuantity")
					session("itemPrice" & cartCount ) = rsDB("itemPrice")
					if cartCount >= application("cartSize") then exit do	' max cart size			
					rsDB.moveNext
				loop
				rsDB.close

'				******	first time to edit order page : New order: orderID = 0
				else ' first time to edit order page, New order: orderID = 0
					dateAdded = date()
					dateUpdated = date()
					shipMethodID = 2 ' default - UPS ground
					orderMethodID = 2 ' phone by default
					orderType = 0 ' web visitor order type
					groupCode = 9999 ' web visitor group
					allDigitalOrder = false
					
					if accountType = 2 then
						groupCode = getGroupCodefromMemberID(ID) ' functions_extras
						orderType = 1 ' full price group leader default
					end if
					
'					Find default account Terms setting
					termsID = null
					rsDB.Open "SELECT accountInfo.termsID FROM accountInfo WHERE ID=" & ID, recordsConn,1,1
					if not rsDB.bof and not rsDB.eof then termsID = rsDB("termsID")
					rsDB.close
					if not isNumeric(termsID) or termsID = "" then termsID = null
					
			end if ' orderID > 0
	end if ' task = "verify"
		
	if isNull(orderMethodID) then orderMethodID = 0

	if not isNumeric(orderType) or orderType = "" or isNull(orderType) then orderType = 6 ' error
	orderTypeText = orderTypes(0,orderType) & " " ' functions_accounts

	if not isDate(dateAdded) then dateAdded = date()
	if not isDate(dateUpdated) then dateUpdated = date()
	
'	Prepare page title text and link options: ( Edit / Create new , delete order, display order	
	if orderID > 0 then
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<b>Editing " & orderTypeText & pageSingle & " #" & orderID & "</font></b>"
		if accountType = 2 then ' group leader
			pageInfo = pageInfo & "<b>&nbsp;for group leader <a href='leaders_edit.asp?ID=" & ID & "' class='linkMed'>" & session("memberName") & "</b></a><br>"
			else
				pageInfo = pageInfo & "<b>&nbsp;for <a href='customers_edit.asp?ID=" & ID & "' class='linkMed'>" & session("memberName") & "</b></a><br>"
		end if	
	'	pageInfo = pageInfo & "<b>&nbsp;for <a href='customers_edit.asp?ID=" & ID & "' class='linkMed'>" & accountName & "</b></a>"
		
		displayOrderHtml = "<img src='../images/system/icon_system_" & frameName & "_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:document.editForm.action='" & frameName & "_edit.asp?task=saveOrder&orderID=" & orderID & "&ID=" & ID & "';document.editForm.submit();"" class='linkMed'>Display the invoice for this order</a>&nbsp;&nbsp;&nbsp;"
		
		if cartCount > 1 then backOrderItemHtml = "<br><img src='../images/system/icon_system_" & frameName & "_backorder_new.gif' width='18' height='18'>&nbsp;<a href='" & frameName & "_backorder.asp?orderID=" & orderID & "' class='linkMed'>Backorder an item from this order</a>&nbsp;&nbsp;&nbsp;"
		if cartCount > 0 then
			dropShipItemHtml = "<br><img src='../images/system/icon_system_" & frameName & "_dropship_new.gif' width='18' height='18'>&nbsp;<a href='" & frameName & "_dropship_edit.asp?dropShipID=0&orderID=" & orderID & "' class='linkMed'>Drop Ship an item from this order</a>&nbsp;&nbsp;&nbsp;"
			if isDate(dateCancelled) or isDate(shipDate) then
				dropShipItemHtml = "<br>"'"<img src='../images/system/icon_system_orders_dropship.gif' width='18' height='18'>&nbsp;No Drop Ship PO's allowed for shipped or cancelled orders"
			end if
			dropShipItemHtml = dropShipItemHtml & "<img src='../images/system/icon_system_" & frameName & "_dropship_display.gif' width='18' height='18'>&nbsp;<a href='" & frameName & "_dropship.asp?search=yes&searchField=orderID&searchText=" & orderID & "' class='linkMed'>View Drop Ship purchase orders from this order</a>&nbsp;&nbsp;&nbsp;"
			
		end if
		
		backOrderItemHtml = "&nbsp;<br>" ' asi specific
		dropShipItemHtml = "&nbsp;" ' asi specific
	'	backOrderItemHtml = "&nbsp;" ' asi specific
		
		if isNull(dateCancelled) then
			pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
			else
				pageInfoDeleteHtml = "<img src='../images/system/icon_cancelled.gif' width='14' height='12'>&nbsp;<font color='#990000'>This order has been cancelled on " & dateCancelled & "&nbsp;&nbsp;&nbsp;"
		end if
		else ' orderID = 0 : new record
			extraTitle = "New Order "
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b><font class='fontMed'>Adding a new " & orderTypeText & pageSingle & "</font></b>"
			if accountType = 2 then ' group leader
				pageInfo = pageInfo & "<b>&nbsp;for group leader <a href='leaders_edit.asp?ID=" & ID & "' class='linkMed'>" & session("memberName") & "</b></a><br>"
				else
					pageInfo = pageInfo & "<b>&nbsp;for <a href='customers_edit.asp?ID=" & ID & "' class='linkMed'>" & session("memberName") & "</b></a><br>"
			end if
	'		pageInfo = pageInfo & "<b>&nbsp;for <a href='customers_edit.asp?ID=" & ID & "' class='linkMed'>" & accountName & "</b></a>"
			displayOrderHtml = ""
			backOrderItemHtml = ""
			dropShipItemHtml = ""
			pageInfoDeleteHtml = ""
	end if
	
	pageInfoSaveHtml = "&nbsp;"'<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>&nbsp;&nbsp;&nbsp;"
	
	if allDigitalOrder then shipMethodID = 12 ' digital medium, from shipping table
	if shipMethodID = 12 and not allDigitalOrder then shipMethodID = 2 ' Physical items in order, set to UPS ground
	
'	define global vars for getInvoiceTotals
	originalSalesTax = "recalculate"
	
	salesTaxHtml = ""
	shippingText = ""
	shippingInfoHtml = ""
	
	itemCount = 0
	orderCount = 0' to verify order

'	Generate invoice totals
	subTotal = 0
	itemsWholesaleTotal = 0
	shipCostTotal = 0
	salesTax = 0
	shipWeight = 0
	invoiceTotalNoShipping = getInvoiceTotals(orderID) '  ../ssi/functions_accounts

'	Generate shipping costs and info
	shipCostTotal = 0
	shippingText = ""
	shippingInfoHtml = ""
	call getShippingInfo(shipCountry,shipMethodID) ' shipCountry=country code '  ../ssi/functions_accounts

'	Generate total for invoice
	invoiceTotal = invoiceTotalNoShipping + shipCostTotal
	
	cancelationButton = "<input type='button' class='submit' name='enterCancelledDate' value='Enter Todays Date' onClick=""document.editForm.dateCancelled.value='" & date() & "'"">"
	if isDate(dateCancelled) then cancelationButton = "<input type='button' class='submit' name='unCancelOrder' value='Un-cancel this order' onClick=""document.editForm.dateCancelled.value='';document.editForm.action='" & frameName & "_edit.asp?task=saveOrder&orderID=" & orderID & "&ID=" & ID & "';document.editForm.submit();"">"
		
	newRecord = false
	if task = "saveOrder" then ' save the order
		if orderID = 0 then ' Add a new record to the orders table
			newRecord = true
'			++++++++++++++++++++++++++++++++++++++++
'			+++++	Check to see if customer accountType should be upgraded
		'	SQL = "SELECT account.accountType FROM account WHERE ID=" & ID
		'	rsDB.Open SQL, recordsConn,1,1 ' Get current customer accountType
		'	if not rsDB.bof and not rsDB.eof then accountType = rsDB("accountType")
		'	rsDB.close
		
		'	if isNull(accountType) or accountType = "" or not isNumeric(accountType) then accountType = 3 ' retail customer by default
		
		'	if accountType = 1 then accountType = 4 ' make a pro form applicant a pro form customer
'		'	if accountType = 2 then accountType = 3 ' make an estimate a retail customer

'			Only count paid, non-cancelled orders
		'	if accountType => 3 and accountType <= 6 then ' Check for previous orders from this customer
		'		rsDB.Open "SELECT count(orders.orderID) AS orderCount FROM orders WHERE datePaid IS NOT NULL AND dateCancelled IS NULL AND ID=" & ID, recordsConn,1,1
		'		if not rsDB.bof and not rsDB.eof then
		'			if rsDB("orderCount") > 0 then ' at least one order exists
		'				if accountType = 3 then accountType = 5 ' repeat retail customer
		'				if accountType = 4 then accountType = 6 ' repeat pro-form customer
		'			end if
		'			if rsDB("orderCount") > 5 then ' make into a preferred customer
		'				if accountType = 5 then accountType = 7 ' preferred retail customer
		'				if accountType = 6 then accountType = 8 ' preferred pro-form customer
		'			end if
		'		end if
		'		rsDB.close
		'	end if
			
'			Save new customer accountType
		'	rsDB.Open "UPDATE account SET accountType=" & accountType & " WHERE ID=" & ID, recordsConn,1,3 
'			+++++	End customer accountType upgrade
	
			rsDB.Open "orders",recordsConn ,1,3 ' to orderHistory table
			rsDB.Addnew
			orderID = rsDB("orderID")' get new order number (auto num)
			rsDB("ID") = ID ' account holder ID
			rsDB("timeAdded") = Time()
			rsDB("dateAdded") = Date()
			rsDB.update
			rsDB.close
		end if

'		Save order info to database		
		rsDB.open "SELECT orders.* FROM orders WHERE orderID=" & orderID, recordsConn,1,3
		
		rsDB("orderType") = orderType
		rsDB("groupCode") = groupCode
		rsDB("allDigitalOrder") = allDigitalOrder

		rsDB("invoiceTotal") = checkNull(invoiceTotal,"num")
		rsDB("subTotal") = checkNull(subTotal,"num")
		rsDB("itemsWholesaleTotal") = checkNull(itemsWholesaleTotal,"num")
		rsDB("shipCostTotal") = checkNull(shipCostTotal,"num")
		rsDB("salesTax") = checkNull(salesTax,"num")
		rsDB("shipWeight") = checkNull(shipWeight,"longInt")' grams
		
		rsDB("shipMethodID") = checkNull(shipMethodID,"num")
		rsDB("shipDate") = shipDate
		rsDB("shipNum") = shipNum
		
		rsDB("poNum") = poNum
		rsDB("orderMethodID") = orderMethodID
'		rsDB("comments") = comments
		rsDB("checkNum") = checkNum
				
		rsDB("adjAmount") = adjAmount
		rsDB("adjText") = adjText
		
		rsDB("discountPercent") = 0'discountPercent
'		rsDB("discountName") = discountName
		
		rsDB("datePaid") = datePaid
		rsDB("payMethodID") = payMethodID
		rsDB("termsID") = termsID
		
		rsDB("appCode") = appCode
		rsDB("transactionID") = transactionID
		
		rsDB("dateCancelled") = dateCancelled
		rsDB("dateUpdated") = Date()

		rsDB.Update
		rsDB.Close

'		comments stored in their own table
		call saveComments(orderID,comments) ' ssi/functions_formatting
	
'		This routine checks to see if the item is already saved in the orderDetails table.
'		If it is there, the quantity is checked.  If the quantity is the same, the item is left alone.
'		If the quantity is different, the new quantity is saved and the item Stock system is updated accordingly.

'		Save or update order details in database
		for c = 1 to application("cartSize")		
			itemName = null
			shipCost = null
			itemWholesaleCost = null
			itemStock = null
			if session("itemID" & c ) <> "" then' item in cart - prepare to save
'				check for item in existing order in database
				rsDB.Open "SELECT orderDetails.itemQuantity FROM orderDetails WHERE orderID=" & orderID & " AND itemID=" & session("itemID" & c ),recordsConn,1,3
				if not rsDB.BOF and not rsDB.EOF then' item exists in order already
					if rsDB("itemQuantity") <> session("itemQ" & c ) then ' different quantity
						qDifference = rsDB("itemQuantity") - session("itemQ" & c )' get difference
						rsDB("itemQuantity") = session("itemQ" & c ) ' update order details to new quantity
						rsDB.update
						if application("stockSystem") <> "noTrack" then' adjust stock
							rsDB.close
							rsDB.Open "SELECT items.itemStock FROM items WHERE itemID=" & session("itemID" & c ), productsConn , 1,3
							if not rsDB.BOF and not rsDB.EOF then
								itemStock = rsDB("itemStock") + qDifference' add or remove item quantity
								rsDB("itemStock") = itemStock
								rsDB.update
							end if
						end if' application("stockSystem") <> "noTrack"
					end if' rsDB("itemQuantity") <> session("itemQ" & c )
					rsDB.close
					
					else' this item not in order details yet - add it
						rsDB.close
					'	rsDB.Open "SELECT items.proPrice, items.itemName, items.itemRetailPrice, items.clearanceItem, items.clearancePrice, items.shipCost, items.itemWholesaleCost, items.itemStock, items.itemWeight FROM items WHERE itemID=" & session("itemID" & c ), productsConn , 1,3
					'	rsDB.Open "SELECT items.itemName, items.itemRetailPrice, items.clearanceItem, items.clearancePrice, items.activeRecord, items.itemStock, items.shipCost, items.itemWholesaleCost, items.itemWeight FROM items WHERE itemID=" & session("itemID" & c ), productsConn , 1,3
						rsDB.Open "SELECT items.itemName, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.clearancePrice, items.clearanceItem, items.activeRecord, items.itemStock, items.shipCost, items.itemWholesaleCost, items.itemWeight FROM items WHERE itemID=" & session("itemID" & c ), productsConn,1,3
						if not rsDB.BOF and not rsDB.EOF then
							itemName = checkNull(rsDB("itemName"),50)
							shipCost = checkNull(rsDB("shipCost"),"num")
							itemWeight = checkNull(rsDB("itemWeight"),"int")' grams
							itemWholesaleCost = checkNull(rsDB("itemWholesaleCost"),"num")
							orderTypes(1,0) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
							orderTypes(1,1) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
							orderTypes(1,2) = currencyTest(rsDB("itemPrice2")) ' functions_record_display
							orderTypes(1,3) = currencyTest(rsDB("itemPrice3")) ' functions_record_display
							orderTypes(1,4) = currencyTest(rsDB("itemPrice4")) ' functions_record_display
							orderTypes(1,5) = currencyTest(rsDB("itemPrice5")) ' functions_record_display
							orderTypes(1,6) = orderTypes(1,1)
					
				'			Remove items from stock
							if application("stockSystem") <> "noTrack" then
								itemStock = rsDB("itemStock") - session("itemQ" & c )
								rsDB("itemStock") = itemStock
							end if
							rsDB.Update
							itemCount = itemCount + session("itemQ" & c ) ' total number of items in order - used for perItem shipping method
							
							itemPrice = 0
							if isNumeric(orderTypes(1,orderType)) then itemPrice = cDbl(orderTypes(1,orderType))
						'	itemPrice = getPrice(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))'  ../ssi/functions_products 
						
						end if
						rsDB.close

						rsDB.Open "orderDetails", recordsConn, 1, 3 ' save to orderDetails table
						rsDB.AddNew
						rsDB("orderID") = orderID
						rsDB("itemID") = session("itemID" & c )
						rsDB("itemName") = itemName
						rsDB("itemQuantity") = session("itemQ" & c )
						rsDB("itemPrice") = itemPrice ' session("itemPrice" & c)
						rsDB("itemWholesaleCost") = itemWholesaleCost
						rsDB("shipCost") = shipCost
						rsDB("itemWeight") = itemWeight' grams
						rsDB.Update
						rsDB.Close
				end if' not rsDB.BOF and not rsDB.EOF
				
			end if ' session("itemID" & c ) <> ""		
		next
		
		if task = "saveOrder" then
			set rsDB = Nothing
			if newRecord then
				countOrder = true
				if countOrder then ' stats being used for moreInfo and survey requests
				'	++++++++++++++++++++++++++++++++++++++++++++++++++++
				'	+++++	stats web counter component    +++++++++++
				'	+++++	order counter
				'	+++++	stats tracker ver 4.0 : 3/6/2006

				'	statsPath = Server.MapPath("/_private/stats.mdb")
				'	statsConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & statsPath & ";"
						
					Set rsDB = Server.CreateObject("ADODB.Recordset")
					Set rsDB2 = Server.CreateObject("ADODB.Recordset")
									
				'	+++++++++++ Save stats request info to stats.mdb  +++++++++++++
					SQL = "SELECT stats.* FROM stats WHERE ID=1"
					rsDB.Open SQL,statsConn,1,3' statsConn in ssi/dbconn.asp
					if not rsDB.BOF and not rsDB.EOF then
						currentDate = rsDB("currentDate")
						
						rsDB("totalRecord1") = rsDB("totalRecord1") + 1
	'					Update proform count also
						if session("proForm") then rsDB("totalRecord2") = rsDB("totalRecord2") + 1
						
						rsDB.Update
										
						SQL = "SELECT monthlyData.record1,monthlyData.record2 FROM monthlyData WHERE statDate=#" & month(currentDate) & "/1/" & year(currentDate) & "#"
						rsDB2.Open SQL,statsConn,1,3
						if not rsDB2.BOF and not rsDB2.EOF then
							record1 = rsDB2("record1")
							if not isNumeric(record1) then record1 = 0
							rsDB2("record1") = record1 + 1

	'						Update proform count also						
							if session("proForm") then 
								record2 = rsDB2("record2")
								if not isNumeric(record2) then record2 = 0
								rsDB2("record2") = record2 + 1
							end if
							
							rsDB2.Update
						end if
						rsDB2.Close
						Set rsDB2 = Nothing
					end if
					rsDB.Close
					Set rsDB = nothing
							
				'	++++++++ end stats web counter component +++++++++++
				'	++++++++++++++++++++++++++++++++++++++++++++++++++++
				end if ' countOrder
				Response.Redirect( frameName & "_display.asp?task=emailOrder&newRecord=true&orderID=" & orderID)
				else
					Response.Redirect( frameName & "_display.asp?orderID=" & orderID)
			end if
		end if

	end if' Request.Form("saveOrder") = "true"

	makeApaymentLink = "&nbsp;<img src='../images/nav_dot.gif'>&nbsp;<a href=""javascript:openPopupWindow('orders_pay.asp?orderEdit=true&orderID=" & orderID & "',540,320);"" class='linkMed'>Make a Credit Card payment</a>"
	if orderID = 0 then makeApaymentLink = "&nbsp;&nbsp;&nbsp;&nbsp;<a href=""javascript:openPopupWindow('orders_pay.asp?orderEdit=true&orderID=" & orderID & "&invoiceTotal=" & invoiceTotal & "&ID=" & ID & "',540,320);"" class='linkMed'>Make a Credit Card payment</a>"
	if isDate(datePaid) then makeApaymentLink = ""
	
	if orderID > 0 then sendShipEmailHtml = "&nbsp;&nbsp;<a href='../admin/" & frameName & "_ship.asp?orderID=" & orderID & "' class='formFieldLink'><img src='../images/system/icon_system_emailer_send.gif' width='18' height='18' border='0'>&nbsp;Send shipping info to Customer</a>"
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--		
	function deleteRecord() {
		if (confirm("You are about to cancel this <%=pageSingle%>. Do you wish to proceed?")) {
			document.deleteForm.submit();
			}
		}// deleteRecord()
		
	function dollarsToPercent() {// discount dollar amount entered
		var form = document.editForm
		var discountDollars = form.discountDollars.value;
		var discountPercent = form.discountPercent.value;
		
		if ( discountDollars == "" ) { // no dollar amount
			alert("Please enter a dollar amount to convert to a percentage.");
			form.discountDollars.focus();
			form.discountDollars.select();
			return;
			}

			if ( discountDollars >= .10 ) { //dollar amount filled in - calculate percent
				var thePercent = parseFloat((discountDollars/<%=subTotal%>)*100,2);
				form.discountPercent.value = thePercent;
	//			form.itemWeightLbs2.value = "";
				} else {
					alert("Please enter a dollar amount greater than $0.10.");
					form.discountDollars.focus();
					form.discountDollars.select();
					return;
						}// discountDollars >= 1
	} // function dollarsToPercent() 
	
	function findItem(subType,subPos) {
		if ( subType=='true') {
			var subOT = document.editForm.orderType.options[document.editForm.orderType.selectedIndex].value;
			} else {
				var subOT = document.editForm.orderType.value;
				}
				
		openPopupWindow('orders_item_lookup.asp?ot=' + subOT + '&itemPosition=' + subPos,400,660);
		
		} //
		
	
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 240px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 80px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatLong { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 400px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 240px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatItemNum { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 90px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatDesc { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 340px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatQty { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 40px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 400px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='30'><img src='../images/spacer.gif' width='30' height='1'></td><!-- itemQty  -->
    <td width='90'><img src='../images/spacer.gif' width='90' height='1'></td><!-- itemNum  -->
    <td colspan='2' width='<%=tableWidth-340%>'><img src='../images/spacer.gif' width='<%=tableWidth-340%>' height='1'></td><!-- itemName -->
    <td width='30'><img src='../images/spacer.gif' width='30' height='1'></td><!-- itemStock  -->
    <!--<td width='60'><img src='../images/spacer.gif' width='60' height='1'></td>--><!-- itemWholsalePrice  -->
    <td width='60'><img src='../images/spacer.gif' width='60' height='1'></td><!-- item Price  -->
    <td width='70'><img src='../images/spacer.gif' width='70' height='1'></td><!-- lineItemPrice  -->
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-4%>' height='26'><%=pageTitle%></td>
    <td class='tableStyle2aDiv' colSpan='4' align='right' valign='bottom'><%=pageInfoSaveHtml%><%=pageIconHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><%=pageInfo%><%=displayOrderHtml%><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><%=backOrderItemHtml%><%=dropShipItemHtml%></td>
  </tr>

<form method='post' action='<%=frameName%>_edit.asp?task=verify&orderID=<%=orderID%>&ID=<%=ID%>' id='editForm' name='editForm'>

<%
	if task = "verify" or orderID > 0 then ' display order items
%>
		<tr class='tableHeading2'>
		  <td align='center' valign='bottom'>QTY</td>
		  <td align='left' valign='bottom'>&nbsp;&nbsp;UNIT #</td><!--Item #-->
		  <td colspan='2' align='center' valign='bottom'>DESCRIPTION</td><!--Item name-->
		  <td align='center' valign='bottom'><%if application("stockSystem") = "track" then Response.Write("Stock") else Response.Write("&nbsp;")%></td>
		  <!--<td align='right' valign='bottom'>WHLS.&nbsp;</td>-->
		  <td align='right' valign='bottom'>PRICE&nbsp;</td>
		  <td align='right' valign='bottom'>TOTAL&nbsp;</td>
		</tr>
<%
		Response.write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))

		rowFormat = "tableFont"
		itemStock = "&nbsp;"
		for c = 1 to application("cartSize")
			if session("itemID" & c ) <> "" and isNumeric(session("itemID" & c )) then
		'		rsDB.Open "SELECT items.proPrice, items.itemNum, items.itemName, items.activeRecord, items.itemStock, items.itemWholesaleCost, items.itemRetailPrice, items.clearancePrice, items.clearanceItem FROM items WHERE itemID=" & session("itemID" & c ), productsConn,0,1
				rsDB.Open "SELECT items.itemNum, items.itemName, items.activeRecord, items.itemStock, items.itemWholesaleCost, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.clearancePrice, items.clearanceItem FROM items WHERE itemID=" & session("itemID" & c ), productsConn,0,1
				if not rsDB.EOF and not rsDB.BOF then' products found
					itemID = session("itemID" & c )
					itemNum = rsDB("itemNum")
					itemName = rsDB("itemName")

					if not isNull(itemNum) then itemNum = left(itemNum,15)
				'	itemNumLink = "<a href='../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "' target='_blank' class='tableLink'>" & itemNum & "</a>"
					itemNumLink = "<a href=""javascript:openPopupWindow('../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "',600,800);"" class='tableLink'>" & itemNum & "</a>"
					
					if isNull(itemName) then itemName = "No name found"
					itemName = left(itemName,50)
					if not rsDB("activeRecord") then itemName = "<strike>" & itemName & "</strike>"
				'	itemNameLink = "<a href='../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "' class='tableLink'>" & itemName & "</a>"
					itemNameLink = "<a href=""javascript:openPopupWindow('../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "',600,800);"" class='tableLink'>" & itemName & "</a>"
						
				'	previewLink = "<a href='../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "' class='tableLink'><img src='../images/system/icon_preview.gif' width='18' height='18' border='0'></a>"
					previewLink = "<a href=""javascript:openPopupWindow('../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "',600,800);"" class='tableLink'><img src='../images/system/icon_preview.gif' width='18' height='18' border='0'></a>"
						
					activeRecordLink = "&nbsp;"
					if rsDB("activeRecord") then activeRecordLink = "<img src='../images/system/icon_check.gif' width='18' height='18'>"
					
					itemWholesaleCost = currencyTest(rsDB("itemWholesaleCost")) '  ../ssi/functions_formatting
					orderTypes(1,0) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
					orderTypes(1,1) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
					orderTypes(1,2) = currencyTest(rsDB("itemPrice2")) ' functions_record_display
					orderTypes(1,3) = currencyTest(rsDB("itemPrice3")) ' functions_record_display
					orderTypes(1,4) = currencyTest(rsDB("itemPrice4")) ' functions_record_display
					orderTypes(1,5) = currencyTest(rsDB("itemPrice5")) ' functions_record_display
					orderTypes(1,6) = orderTypes(1,1)
					
					itemPrice = 0
					if isNumeric(orderTypes(1,orderType)) then itemPrice = cDbl(orderTypes(1,orderType))
					lineItemPrice = itemPrice * session("itemQ" & c )' price * quantity
			'		itemPrice = getPrice(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))'  ../ssi/functions_products
			'		priceToDisplay = getPriceText(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))'  ../ssi/functions_products
					
					if application("stockSystem") = "track" then itemStock = rsDB("itemStock")' track / noTrack

					Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
					Response.Write("<td align='center'>" & session("itemQ" & c ) & "</td>" & chr(10))' quantity
					Response.Write("<td align='left' height='18'>" & itemNumLink & "</td>" & chr(10))
					Response.Write("<td colspan='2' align='left'>" & itemNameLink & "</td>" & chr(10))
					Response.Write("<td align='center'>" & itemStock & "</td>" & chr(10))
				'	Response.Write("<td align='right'>" & itemWholesaleCost & "&nbsp;</td>" & chr(10))
				'	Response.Write("<td align='right'>" & priceToDisplay & "&nbsp;</td>" & chr(10))
					Response.Write("<td align='right'>" & currencyTest(itemPrice) & "&nbsp;</td>" & chr(10))
					Response.Write("<td align='right'>" & currencyTest(lineItemPrice) & "&nbsp;</td>" & chr(10)) '  ../ssi/functions_formatting
					Response.Write("</tr>" & chr(10))
						
					if rowFormat = "tableFont" then
						rowFormat = "tableFont2"
						else
							rowFormat = "tableFont"
					end if
				end if
				rsDB.Close
			end if
		next
	
		taxableTotal = subTotal
		
		Response.write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))

'		display Merchandise total (subTotal) and site-wide sale discount if any
		if discountPercent <> 0 then ' set by checkForDiscount() '  ../ssi/functions_accounts
'			update taxableTotal
			taxableTotal = subTotal - round((subTotal * discountPercent),2)

			Response.Write("<tr class='tableFont'><td align='right' colspan='" & colSpan-1 & "'>Merchandise total:&nbsp;</td>" & chr(10))
			Response.Write("<td align='right' colspan='1'>" & currencyTest(subTotal) & "&nbsp;</td>" & chr(10)) '  ../ssi/functions_formatting
			
			Response.Write("<tr class='tableFont'><td align='right' colspan='" & colSpan-1 & "'>" & discountName & " discount:&nbsp;</td>" & chr(10))
			Response.Write("<td align='right' colspan='1'>-" & currencyTest(round(subTotal * discountPercent,2)) & "&nbsp;</td>" & chr(10)) '  ../ssi/functions_formatting

			Response.write("<tr><td align='right' colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='300' height='2'></td></tr>" & chr(10))

		end if
		
'		taxableTotal : ( subTotal - (subTotal * discountPercent))
		Response.Write("<tr class='tableFont'><td align='right' colspan='" & colSpan-1 & "'>Taxable total:&nbsp;</td>" & chr(10))
		Response.Write("<td align='right' colspan='1'>" & currencyTest(taxableTotal) & "&nbsp;</td>" & chr(10)) '  ../ssi/functions_formatting

'		sales tax		
		if salesTax > 0 then ' set by getInvoiceTotals()
			Response.Write("<tr class='tableFont'><td align='right' colspan='" & colSpan-1 & "'>" & salesTaxHtml & "</td>" & chr(10))
			Response.Write("<td align='right' colspan='1'>" & currencyTest(salesTax) & "&nbsp;</td>" & chr(10)) '  ../ssi/functions_formatting
		end if

'		shipping  ' set by getInvoiceTotals - ../ssi/functions_products
		Response.Write("<tr class='tableFont'><td align='right' colspan='" & colSpan-1 & "'>" & shippingInfoHtml & "</td>" & chr(10))
		Response.Write("<td align='right' colspan='1'>" & currencyTest(shipCostTotal) & "&nbsp;</td>" & chr(10)) '  ../ssi/functions_formatting

		theSubTotal = subTotal - round((subTotal * discountPercent),2) + salesTax + shipCostTotal
		
		if adjAmount <> 0 then
			Response.write("<tr><td align='right' colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='300' height='2'></td></tr>" & chr(10))
'			display subtotal
			Response.Write("<tr class='tableFont'><td align='right' colspan='" & colSpan-1 & "'>Sub total:&nbsp;</td>" & chr(10))
			Response.Write("<td align='right' colspan='1'>" & currencyTest(theSubTotal) & "&nbsp;</td>" & chr(10)) '  ../ssi/functions_formatting
'			display adjustment text and amount
			Response.Write("<tr class='tableFont'><td  align='right' colspan='" & colSpan-1 & "'>" & fontFace & "Order adjustment (" & adjText & "):&nbsp;</font></td>" & chr(10))
			Response.Write("<td align='right' colspan='1'>" & currencyTest(adjAmount) & "&nbsp;</td>" & chr(10)) '  ../ssi/functions_formatting
		end if
		
		Response.write("<tr><td align='right' colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='300' height='2'></td></tr>" & chr(10))

'		order total -  ' set by getInvoiceTotals - ../ssi/functions_products
		Response.Write("<tr class='tableFont'><td height='20' align='right' colspan='" & colSpan-1 & "'>Order total:&nbsp;</td>" & chr(10))
		Response.Write("<td align='right' colspan='1'>" & currencyTest(invoiceTotal) & "&nbsp;</td>" & chr(10)) '  ../ssi/functions_formatting
		
%>
	  <tr>
	    <td colspan='<%=colSpan%>' align='center'>&nbsp;<br><input type='button' class='submit' name='saveTheOrder' value='Update And Save The Order' onClick="document.editForm.action='<%=frameName%>_edit.asp?task=saveOrder&orderID=<%=orderID%>&ID=<%=ID%>';document.editForm.submit();">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<input type='submit' class='submit' name='submit1' value='Update And Review The Order'></td>
	  </tr>
	<tr>
		<td colspan='<%=colSpan%>'>&nbsp;</td>
	</tr>
  <tr>
    <td colspan='<%=colSpan%>'><%if session("proForm") then Response.Write("<font class='fontSmall'>&nbsp;*&nbsp;<font color='#cc9933'>Pro-form prices will be applied to this order.</font></font></td><br>")%></td>
  </tr>
<%
		else
			call newItemsForm()
	end if ' if task = "verify" or orderID > 0	
	colSpan = 2
%>
</center></div>
</table>

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading2'>
	<td width='180'><img src='../images/spacer.gif' width='180' height='1'></td>
	<td width="<%=tableWidth-180%>"><img src='../images/spacer.gif' width="<%=tableWidth-180%>" height='1'></td>
  </tr>
  <tr class='heading2'>
	<td colspan='<%=colSpan%>' height='22'><%=extraTitle%>Information And Discounts</td>
  </tr>
<%	if orderID > 0 then %>
		<tr>
		  <td colspan='<%=colSpan%>' height='22'>This order was created on <%=weekdayname(weekday(dateAdded))%>,&nbsp;<%=dateAdded%> and was last updated on <%=weekdayname(weekday(dateUpdated))%>, <%=dateUpdated%>.</td>
		</tr>
		<input type='hidden' name="dateAdded" value="<%=dateAdded%>">
  		<input type='hidden' name="dateUpdated" value="<%=dateUpdated%>">
<%	end if	%>
  <tr>
    <td colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;<b>Order type:</b>&nbsp;</td>
    <td>
<%	
	orderTypeEdit = false
	if isDate(datePaid) or (orderID > 0) then orderTypeEdit = true
	
	if orderTypeEdit then ' and orderType > 2 ) then ' no edit allowed
	'	Response.Write(getAccountTypeText(orderType) & chr(10)) ' functions_extras
		Response.Write("<input type='hidden' name='orderType' value='" & orderType & "'>")
		Response.Write(orderTypes(0,orderType) & chr(10))
		
		else ' allow drop down menu
		'	call accountTypes("orderType",orderType) ' functions_extras
			Response.Write("<select name='orderType' class='editFormSelectFieldFormat'>" & chr(10))
			Response.Write("  <option value='0'>- Select the type of order</option>" & chr(10))
			for c = 0 to orderTypeCount
				Response.Write("<option value='" & c & "'")
				if cStr(orderType) = cStr(c) then Response.Write(" selected")
				Response.Write(">" & orderTypes(0,c) & "</option>" & chr(10))
			next
			Response.Write("</select>" & chr(10))
	end if
	%></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Group Code:&nbsp;</td>
    <td><input type='text' class='editFormTextFormatShort' name="groupCode" value="<%=groupCode%>" size="8"></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Order method:&nbsp;</td>
	<td>
<%
	if orderID = 0 or session("webMasterAccess") then ' show order method drop down menu - webmaster can always update
		Response.Write("<select name='orderMethodID' class='editFormSelectFieldFormat' onChange='document.editForm.comments.focus();'>" & chr(10))
		Response.Write("  <option value='0'>- Select an order placement method</option>" & chr(10))
		
		for c = 1 to orderMethodCount
			Response.Write("<option value='" & c & "'")
			if cStr(orderMethodID) = cStr(c) then Response.Write(" selected")
			Response.Write(">" & orderMethods(c) & "</option>" & chr(10))
		next
		
		Response.Write("</select>" & chr(10))
		else
			Response.Write(orderMethods(orderMethodID))
			Response.Write("<input type='hidden' name='orderMethodID' value=' & orderMethodID & '>")
	end if
%>	
	</td>
  </tr>
  <tr>
	<td height='22'>&nbsp;Order comments:&nbsp;</td>
	<td><textarea name="comments" class='editFormTextAreaFormat' rows="5" cols="35" wrap="virtual"><%=comments%></textarea></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width='10' height='6'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;<b>Merchandise discount: %</b></td>
    <td><input type='text' class='editFormTextFormatShort' name="discountPercent" value="<%=discountPercent*100%>" size="8">&nbsp;or $<input type='text' class='editFormTextFormatShort' name="discountDollars" value="<%=discountDollars%>" size="8" onBlur='dollarsToPercent();'>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:dollarsToPercent();' class='linkMed'>Calculate percentage</a></td>
  </tr>
  <tr>
    <td></td>
    <td><small><small>(Enter percentage or dollar amount to discount before-tax merchandise total)</small></small></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Discount reason:&nbsp;</td>
    <td><input type='text' class='editFormTextFormatLong' name="discountName" value="<%=discountName%>" size='50' maxlength="100"></td>
  </tr>
<%
	if siteWideSaleInProgressText <> "" then
		Response.Write("<tr><td height='22'></td>" & chr(10))
		Response.Write("<td><font color='#990000'>" & siteWideSaleInProgressText & "</font></td></tr>" & chr(10))
	end if
%>
  <tr>
    <td colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width='10' height='6'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;<b>Order adjustment:&nbsp;$</b></td>
    <td><input type='text' class='editFormTextFormatShort' name="adjAmount" value="<%=adjAmount%>" size="8">&nbsp;<small><small>(Enter + or - dollar amount to discount after-tax invoice total)</small></small></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Adjustment reason:&nbsp;</td>
    <td><input type='text' class='editFormTextFormatLong' name="adjText" value="<%=adjText%>" size='50' maxlength="100"></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>' align='center'>&nbsp;<br><input type='button' class='submit' name='saveTheOrder' value='Update And Save The Order' onClick="document.editForm.action='<%=frameName%>_edit.asp?task=saveOrder&orderID=<%=orderID%>&ID=<%=ID%>';document.editForm.submit();">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<input type='submit' class='submit' name='submit1' value='Update And Review The Order'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
</center></div>
</table>

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading2'>
	<td width='180'><img src='../images/spacer.gif' width='180' height='1'></td>
	<td width="<%=tableWidth-180%>"><img src='../images/spacer.gif' width="<%=tableWidth-180%>" height='1'></td>
  </tr>
  <tr class='heading2'>
	<td colspan='<%=colSpan%>' height='22'><%=extraTitle%> Tracking</td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width='10' height='6'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;<b>Payment date:</b>&nbsp;</td>
    <td><input type='text' class='editFormTextFormatShort' name="datePaid" value="<%=datePaid%>" size="8">&nbsp;<input type='button' class='submit' name='enterDate' value='Enter Todays Date' onClick="document.editForm.datePaid.value='<%=date()%>'"><%=makeApaymentLink%></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Terms:&nbsp;</td>
    <td><select class='editFormSelectFieldFormat' name="termsID" size="1">
	<option value="">- No terms</option>
<%
	    SQL = "SELECT terms.termsID, terms.terms FROM terms ORDER BY terms"
		rsDB.Open SQL, recordsConn, 0,1
	    while not rsDB.EOF
			Response.Write("<option value='" & rsDB("termsID") & "'" )
			If termsID = rsDB("termsID") then Response.Write(" selected") end if
			Response.Write(">" & rsDB("terms") & "</option>" & chr(10))
			rsDB.MoveNext
		wend
		rsDB.Close		
%>
	</select>
	</td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Payment method:&nbsp;</td>
    <td>
		<select class='editFormSelectFieldFormat' name='payMethodID' onChange='document.editForm.appCode.focus()'>
			<option value='0'>- Select a payment method</option>
			<option value='2'<%if payMethodID=2 then Response.Write(" selected")%>>PayPal</option>
			<option value='3'<%if payMethodID=3 then Response.Write(" selected")%>>Credit card</option>
			<option value='1'<%if payMethodID=1 then Response.Write(" selected")%>>Check / Money order</option>
			<option value='4'<%if payMethodID=4 then Response.Write(" selected")%>>Cash</option>
			<option value='6'<%if payMethodID=6 then Response.Write(" selected")%>>Bank Wire</option>
			<option value='5'<%if payMethodID=5 then Response.Write(" selected")%>>Other</option>
		</select></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Approval code:&nbsp;</td>
    <td><input type='text' class='editFormTextFormatShort' name="appCode" value="<%=appCode%>" size='20' maxlength='20'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Transaction ID:&nbsp;</td>
    <td><input type='text' class='editFormTextFormatShort' name="transactionID" value="<%=transactionID%>" size='20' maxlength='10'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Check number:&nbsp;</td>
    <td><input type='text' class='editFormTextFormatShort' name="checkNum" value="<%=checkNum%>" size='20' maxlength='15'></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width='10' height='6'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;<b>Shipping date:</b>&nbsp;</td>
    <td><input type='text' class='editFormTextFormatShort' name="shipDate" value="<%=shipDate%>" size="8">&nbsp;<input type='button' class='submit' name='enterShipDate' value='Enter Todays Date' onClick="document.editForm.shipDate.value='<%=date()%>'"><%=sendShipEmailHtml%></td>
  </tr>
  <tr>
	<td height='22'>&nbsp;Ship method:&nbsp;</td>
	<td><%Response.write(getShipMethodHtml("shipMethodID",shipMethodID,true,true)) ' subShowMenu,subShowAll%>&nbsp;<small><small>(* Method not displayed to customers)</small></small></td>
  </tr>
  <tr>
	<td height='22'>&nbsp;Tracking #:&nbsp;</td>
	<td><input type='text' class='editFormTextFormat' size='20' name="shipNum" value="<%=shipNum%>" maxlength='20'></td>
  </tr>
  <tr>
	<td height='22'>&nbsp;Purchase order #:&nbsp;</td>
	<td><input type='text' class='editFormTextFormatShort' size="15" name="poNum" value="<%=poNum%>" maxlength="15"></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width='10' height='6'></td>
  </tr>
<%
	if isDate(shipDate) and not isDate(dateCancelled) then ' do not allow cancellation date to be entered
%>
		<tr>
		  <td height='22'>&nbsp;<b>Cancellation date:</b>&nbsp;</td>
		  <td>Shipped orders cannot be cancelled</td>
		</tr>
		<input type='hidden' name="dateCancelled" value="">
<%
		else ' show cancellation date field
%>
			<tr>
			  <td height='22'>&nbsp;<b>Cancellation date:</b>&nbsp;</td>
			  <td><input type='text' class='editFormTextFormatShort' name="dateCancelled" value="<%=dateCancelled%>" size="8">&nbsp;<%=cancelationButton%></td>
			</tr>
<%
	end if
%>
  <input type='hidden' name="originalDateCancelled" value="<%=dateCancelled%>">
  <tr>
    <td colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width='10' height='6'></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>' align='center'>&nbsp;<br><input type='button' class='submit' name='saveTheOrder' value='Update And Save The Order' onClick="document.editForm.action='<%=frameName%>_edit.asp?task=saveOrder&orderID=<%=orderID%>&ID=<%=ID%>';document.editForm.submit();">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<input type='submit' class='submit' name='submit1' value='Update And Review The Order'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
</table>
</center></div> 

<%	
	if task = "verify" or task = "saveOrder" or orderID > 0 then call newItemsForm()
	
	sub newItemsForm()
		oldColSpan = colSpan
		colSpan = 4
%>
<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading2'>
	<td width="100"><img src='../images/spacer.gif' width="100" height='1'></td>
	<td width="<%=tableWidth-250%>"><img src='../images/spacer.gif' width="<%=tableWidth-250%>" height='1'></td>
	<td width='50'><img src='../images/spacer.gif' width='50' height='1'></td>
	<td width="100"><img src='../images/spacer.gif' width="100" height='1'></td>
  </tr>
		<tr class='heading2'>
			<td colspan='<%=colSpan%>' height='22'><%=extraTitle%>Items</td>
		</tr>
		<tr>
		  <td colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width='10' height='10'></td>
		</tr> 
<%	if not isDate(dateCancelled) and not isDate(shipDate) then ' display order entry info for active and un-shipped orders only %>
		
		<tr>
		  <td>&nbsp;&nbsp;&nbsp;&nbsp;<u>Item #</u></td>
		  <td><u>Description</u></td>
		  <td align='center'><u>Quantity</u></td>
		  <td>&nbsp;</td>
		</tr>
<%
	end if
	
	if isDate(dateCancelled) then
		Response.Write("<tr><td colspan='" & colSpan & "' align='center'>This order has been cancelled and the merchandise items cannot be modified.<br>&nbsp;</td></tr>" & chr(10))
		else
			if isDate(shipDate) then
				Response.Write("<tr><td colspan='" & colSpan & "' align='center'>This order has been shipped and the merchandise items cannot be modified.<br>&nbsp;</td></tr>" & chr(10))
			end if
	end if

	colSpan = 4
	
	for c = 1 to 6 ' application("cartSize") ' display edit item field or <hidden> field
		call displayFields(c,session("itemID" & c ),session("itemPrice" & c ),session("itemNum" & c ),session("itemName" & c ),session("itemQ" & c ))' counter,itemID,itemNum,itemName,itemQty
	next


	if not isDate(dateCancelled) and not isDate(shipDate) then%>
	  <tr>
	    <td colspan='<%=colSpan%>' align='center'>&nbsp;<br><input type='submit' class='submit' name='submit1' value='Update And Review The Order'><br>&nbsp;</td>
	  </tr>
<%	end if	%>

</table>
</center></div>

<%
		colspan = oldColSpan
	end sub
	
	
	sub displayFields (counter,itemID,itemPrice,itemNum,itemName,itemQty)
		Response.Write("<tr>") & chr(10)
		Response.Write("	<input type='hidden' name='itemID" & counter & "' value=""" & itemID & """>" & chr(10))
		Response.Write("	<input type='hidden' name='itemPrice" & counter & "' value=""" & itemPrice & """>" & chr(10))
		if not isDate(dateCancelled) and not isDate(shipDate) then' display item entry fields
			Response.Write("	<td height='22'>&nbsp;<input type='text' class='editFormTextFormatItemNum' name='itemNum" & counter & "' value=""" & itemNum & """ size='10'></td>" & chr(10))
			Response.Write("	<td><input type='text' class='editFormTextFormatDesc' name='itemName" & counter & "' value=""" & itemName & """ size='40'></td>" & chr(10))
			Response.Write("	<td align='center'><input type='text' class='editFormTextFormatQty' name='itemQty" & counter & "' value=""" & itemQty & """ size='4'></td>" & chr(10))
			Response.Write("	<td align='center'>")
'			if itemID = "" then Response.Write("<input type='button' class='submit' name='find" & counter & "' value='Find Item' onClick=""openPopupWindow('orders_item_lookup.asp?ot=" & orderType & "&itemPosition=" & counter & "',400,660);"">")
			if itemID = "" then ' display Find Item button
				Response.Write("<input type='button' class='submit' name='find" & counter & "' value='Find Item' onClick=""findItem('" & orderTypeEdit & "'," & counter & ");"">")
				
			end if
			Response.Write("</td>" & chr(10))
			else
				Response.Write("	<input type='hidden' name='itemQty" & counter & "' value='" & itemQty & "'>" & chr(10))
		end if
		Response.Write("</tr>" & chr(10))
	end sub
	
%>

</form>

<form method='post' action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type='hidden' name='box1' value='<%=orderID%>'>
</form>

<p align='center'><img src='../images/system/icon_system_customers_edit.gif' width='18' height='18'>&nbsp;<a href="customers_edit.asp?ID=<%=ID%>" class='linkMed'>View the account for <%=session("memberName")%></a></p>

<p>&nbsp;</p>

</body>
</html>