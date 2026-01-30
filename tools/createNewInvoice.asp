<%

	Response.Buffer = true
	if isNumeric(Request.QueryString("gc")) and Request.QueryString("gc") <> "" then
'		Get the ID# of the group being selected and compare it to the currently
'		logged in member.  If passAccess is set allow admin access and set new memberID from group
		session("memberGroupCode") = cInt(Request.QueryString("gc"))
		testGroupID = getMemberIDfromGroupCode(session("memberGroupCode")) ' functions_extras
		if testGroupID = session("memberID") or session("passAccess") or session("memberID") = 887 then ' admin or leader of group
			if session("memberID") = 887 then testGroupID = session("memberID")
			session("memberID") = testGroupID ' set if this is an admin coming in
			session("memberName") = getAccountName(session("memberID")) ' set if this is an admin coming in
			session("memberAccess") = true ' set if this is an admin coming in
			session("accountType") = 2 ' set if this is an admin coming in ' group leader by default
			else ' access denied, will catch a leader trying to view a group not in their network
				set rsDB = nothing
				Response.Redirect("account_login.asp?task=logout")
		end if
		if session("passAccess") and Request.QueryString("task") = "full" then Response.Redirect("account_admin.asp")
	end if				
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_products.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_accounts.asp'-->

<%
'	+++++	Define page vars
	dim aUsers, oUsers, aaUsers, aoUsers, tUsers
	dim eCount, aeCount, tEval
	pageSingle = "order"
	frameName = "orders2"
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

'	Check for gc for a new order
	urlGroupCode = Request.Form("groupCode")
	if isNumeric(urlGroupCode) and urlGroupCode <> "" then urlGroupCode = cInt(urlGroupCode)

	accountType = getLogAccountType(urlGroupCode) ' functions_accounts
	session("memberName") = getMemberName(ID) ' functions_accounts
	shipState = getShipState(ID) ' functions_accounts
	shipCountry = getShipCountry(ID) ' functions_accounts
		
'	Check for shipping discount
'	shipDisplayDiscount = false
'	shipDiscountPercent = 0
'	shipDiscountName = ""
'	colorCode = ""
'	shipDiscountThreshold = 0
'	activeRetail = false
'	activePro = false
'	call checkForShippingDiscount() ' ../ssi/functions_accounts

'	Check for site-wide sale in progress
	siteWideSaleInProgressText = ""
	displayDiscount = false
	discountPercent = 0
	discountName = ""
	colorCode = ""
'	call checkForDiscount() '  ../ssi/functions_accounts
'	if discountPercent > 0 then siteWideSaleInProgressText = "%" & discountPercent*100 & " off site-wide sale in progress"

	orderMethodCount = 10 ' use in admin/orders_display, admin/orders_edit, and store/account_order_display.asp
	dim orderMethods(10)
	orderMethods(0) = "N/A"
	orderMethods(1) = "Website"
	orderMethods(2) = "Phone"
	orderMethods(3) = "Fax"
	orderMethods(4) = "In person"
	orderMethods(5) = "Other method"
	orderMethods(6) = "Email"
	orderMethods(7) = "ASI Admin"
	orderMethods(8) = "Group request form"
	orderMethods(9) = "Auto-bill (Daily)"
	orderMethods(10) = "Group close (RC)"
	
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
		'orderTypeID = checkNull(Request.Form("orderTypeID"),"int")		
		orderTypeID = accountType
'		Response.Write("<br>orderTypeID=" & orderTypeID)

		for c = 1 to application("cartSize")
			session("itemID" & c ) = Request.Form("itemID" & c)' set up to use getInvoiceTotals
			a = session("itemID" & c )
			'response.write( c & "itemID)" & a & "<br />" )

			session("itemNum" & c ) = Request.Form("itemNum" & c)
			'response.write(c & " itemNum)" & session("itemNum" & c ) & "<br />" )

			session("itemName" & c ) = Request.Form("itemName" & c)
			'response.write(c & "itemName)" & session("itemName" & c ) & "<br />" )

			session("itemQ" & c ) = checkNull(Request.Form("itemQty" & c),"num")
			'response.write(c & "itemQ)" & session("itemQ" & c ) & "<br />" )
			
'			Get proper itemPrice determined by orderTypeID
			session("itemPrice" & c) = 0 ' default
			if session("itemID" & c ) <> "" and isNumeric(session("itemID" & c )) then 
				rsDB.Open "SELECT items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.itemPrice6 FROM products.items WHERE itemID=" & session("itemID" & c ), productsConn,1,3
				if not rsDB.EOF and not rsDB.BOF then ' find product from itemNum
					orderTypes(1,0) = (rsDB("itemRetailPrice")) ' functions_record_display
					orderTypes(1,1) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
					orderTypes(1,2) = currencyTest(rsDB("itemPrice2")) ' functions_record_display
					orderTypes(1,3) = currencyTest(rsDB("itemPrice3")) ' functions_record_display
					orderTypes(1,4) = currencyTest(rsDB("itemPrice4")) ' functions_record_display
					orderTypes(1,5) = currencyTest(rsDB("itemPrice5")) ' functions_record_display
					orderTypes(1,6) = currencyTest(rsDB("itemPrice6")) ' functions_record_display
'					orderTypes(1,7) = orderTypes(1,1)
					session("itemPrice" & c ) = cDbl(orderTypes(1,orderTypeID)) ' orderTypes set in ssi/functions_accounts
				end if
				rsDB.close
			end if
					
			if session("itemNum" & c ) <> "" and session("itemID" & c ) = "" then ' item num manually entered
'				rsDB.open "SELECT items.itemID, items.itemName, items.itemRetailPrice, items.clearanceItem, items.clearancePrice, items.proPrice FROM items WHERE itemNum='" & session("itemNum" & c ) & "'", productsConn,0,1
				rsDB.Open "SELECT items.itemName, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.itemPrice6, items.clearancePrice, items.clearanceItem, items.activeRecord, items.itemStock, items.shipCost, items.itemWholesaleCost, items.itemWeight FROM products.items WHERE itemID=" & session("itemID" & c ), productsConn,1,3
				if not rsDB.EOF and not rsDB.BOF then' find product from itemNum
					session("itemID" & c ) = rsDB("itemID")
					session("itemName" & c ) = rsDB("itemName")
					orderTypes(1,0) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
					orderTypes(1,1) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
					orderTypes(1,2) = currencyTest(rsDB("itemPrice2")) ' functions_record_display
					orderTypes(1,3) = currencyTest(rsDB("itemPrice3")) ' functions_record_display
					orderTypes(1,4) = currencyTest(rsDB("itemPrice4")) ' functions_record_display
					orderTypes(1,5) = currencyTest(rsDB("itemPrice5")) ' functions_record_display
					orderTypes(1,6) = currencyTest(rsDB("itemPrice6")) ' functions_record_display
					session("itemPrice" & c ) = cDbl(orderTypes(1,orderTypeID)) ' orderTypes set in ssi/functions_accounts
'					session("itemPrice" & c ) = getPrice(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))'  ../ssi/functions_products
					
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
				rsDB.open "SELECT orderDetails.itemQuantity FROM records.orderDetails WHERE orderID=" & orderID & " AND itemID=" & session("itemID" & c ), recordsConn,0,1
				if not rsDB.BOF and not rsDB.EOF then ' item found
					itemQuantity = rsDB("itemQuantity")
					rsDB.close
					
					SQL = "DELETE FROM records.orderDetails WHERE orderID=" & orderID & " AND itemID=" & session("itemID" & c )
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
				rsDB.open "SELECT items.digitalMedium FROM products.items WHERE itemID=" & session("itemID" & c ), productsConn,0,1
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
		
'jwdt		if asiInOrder > 0 and oasiInOrder > 0 then ' Isolate and convert
'jwdt			if asiUsers > oasiUsers then ' More ASI's
'jwdt				doubleUsers = oasiUsers ' number of OASI's
'jwdt				oasiUsers = 0 ' count moved to doubleUsers
'jwdt				asiUsers = asiUsers - doubleUsers ' Are there extra ASI's being requested? Example: 15 ASI's and 10 OASI's
'jwdt				else ' more OASI's
'jwdt					doubleUsers = asiUsers ' number of ASI's
'jwdt					asiUsers = 0 ' count moved to doubleUsers
'jwdt					oasiUsers = oasiUsers - doubleUsers ' Are there extra OASI's being requested? Example: 10 ASI's and 15 OASI's
'jwdt			end if
'jwdt		end if

'		Shipping info
'		shipDate = checkNull(Request.Form("shipDate"),"date")
		shipDate = FormatDateTime(Date,vbShortDate)
		
		shipMethodID = checkNull(Request.Form("shipMethodID"),"num")
'		if isNumeric(shipMethodID) then shipMethodID = cInt(shipMethodID)' for drop down menu select
		if shipMethodID = 6 and isNull(shipDate) then shipDate = date() ' picked up in person / no ship date entered
		
		shipNum = checkNull(Request.Form("shipNum"),20)' tracking #

'		Order info and discounts
		poNum = checkNull(Request.Form("poNum"),15)
		groupCode = checkNull(Request.Form("groupCode"),"int")

		rsDB.Open "SELECT info.orderTypeID FROM log.info WHERE groupCode=" & groupCode, logConn,1,3
		if not rsDB.BOF and not rsDB.EOF then
			orderTypeID = rsDB("orderTypeID")
		end if
		rsDB.close
		'orderTypeID = checkNull(Request.Form("orderTypeID"),"int")

		orderMethodID = checkNull(Request.Form("orderMethodID"),"int")
		comments = checkNull(Request.Form("comments"),250)
		checkNum = checkNull(Request.Form("checkNum"),15)
				
		discountPercent = checkNull(Request.Form("discountPercent"),"num")
		if isNull(discountPercent) or discountPercent = 0 then ' do not divide by zero
			discountPercent = 0
			else
				discountPercent = discountPercent / 100 ' 25 entered on form should become .25
		end if
		discountName = checkNull(Request.Form("discountName"),100)
	
		adjAmount = checkNull(Request.Form("adjAmount"),"num")
		adjText = checkNull(Request.Form("adjText"),100)

'		Order tracking - payment info
		datePaid = checkNull(Request.Form("datePaid"),"date")
		termsID = checkNull(Request.Form("termsID"),"int")
		payMethodID = checkNull(Request.Form("payMethodID"),"num")
		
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
					rsDB.Open "SELECT itemStock FROM products.items WHERE itemID=" & session("itemID" & c ), productsConn , 1, 3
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
					rsDB.Open "SELECT itemStock FROM products.items WHERE itemID=" & session("itemID" & c ), productsConn , 1, 3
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
		dateClosed = checkNull(Request.Form("dateClosed"),"date")

'For Each item In Request.Form
    'Response.Write item & ": " & Request.Form(item) & "<BR />"
'Next

	'response.end

		else ' first time to edit order page
			for c = 1 to application("cartSize") ' clear cart session vars
				session("itemID" & c ) = ""
				session("itemNum" & c ) = ""
				session("itemName" & c ) = ""
				session("itemQ" & c ) = 0
				session("itemPrice" & c ) = 0
			next
					
			if orderID > 0 then ' if this is an existing order, load order info
				rsDB.open "SELECT orders.* FROM records.orders WHERE orderID=" & orderID, recordsConn,0,1
				if not rsDB.BOF and not rsDB.EOF then ' load order info from database
					orderTypeID = rsDB("orderTypeID")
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
					
					discountPercent = rsDB("discountPercent") ' load discount saved in db
					discountName = rsDB("discountName")
					
					datePaid = rsDB("datePaid")
					payMethodID = rsDB("payMethodID")
					termsID = rsDB("termsID")
					
					appCode = rsDB("appCode")
					transactionID = rsDB("transactionID")
					
					dateCancelled = rsDB("dateCancelled")

					if not isNull(dateCancelled) then
						dateCancelled = setDateV2(rsDB("dateCancelled"))
					end if
					originalDateCancelled = dateCancelled
					
					dateAdded = rsDB("dateAdded")
					dateUpdated = rsDB("dateUpdated")
				end if
				rsDB.close
					
'				comments stored in their own table
				comments = getComments(orderID) ' ssi/functions_extras
			
				cartCount = 0
				rsDB.open "SELECT orderDetails.* FROM records.orderDetails WHERE orderID=" & orderID, recordsConn,0,1
				do while not rsDB.EOF ' load cart array from database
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

'				+++++	Get dateClosed from log
				if isNumeric(groupCode) and groupCode <> "" then
					subSql = "SELECT info.dateClosed FROM log.info WHERE groupCode=" & groupCode
	'				Response.Write("<br>SQL=" & SQL )
					rsDB.Open subSql, logConn,1,1
					if not rsDB.bof and not rsDB.eof then
						dateClosed = rsDB("dateClosed")
					end if
					rsDB.close
				end if
				
'				+++++	first time to edit order page : New order: orderID = 0
				else ' first time to edit order page, New order: orderID = 0
					dateAdded = date()
					dateUpdated = date()
					payMethodID = 1 ' Check / Money order default
					orderMethodID = 7 ' ASI admin by default
					allDigitalOrder = true ' default - digital medium
			'		shipDate = date() ' cannot add. If shipDate no items can be added
					if isNull(orderTypeID) or orderTypeID = "" then orderTypeID = 3
					shipMethodID = 12 ' default - digital medium
					
'					Find default account Terms setting
					rsDB.Open "SELECT accountInfo.termsID FROM records.accountInfo WHERE ID=" & ID, recordsConn,1,1
					if not rsDB.bof and not rsDB.eof then termsID = rsDB("termsID")
					rsDB.close
					if not isNumeric(termsID) or termsID = "" then termsID = 3 ' 30 Days default
					
'					orderTypeID = accountType ' - ASI uses orderTypes system
'					Find default orderTypeID (orderTypes.orderTypeID) settings
					rsDB.Open "SELECT groupInfo.orderTypeID FROM records.groupInfo WHERE ID=" & ID, recordsConn,1,1
					if not rsDB.bof and not rsDB.eof then orderTypeID = rsDB("orderTypeID")
					rsDB.close					
					if not isNumeric(orderTypeID) or orderTypeID = "" then orderTypeID = 2 ' non profit order type by default (orderTypes.orderTypeID)

			end if ' orderID > 0
	end if ' task = "verify"
		
	if isNull(orderMethodID) then orderMethodID = 0

	if not isNumeric(orderTypeID) or orderTypeID = "" or isNull(orderTypeID) then orderTypeID = orderTypeCount+1 ' error - orderTypeCount set in function_accounts
	orderTypeText = orderTypes(0,orderTypeID) & " " ' functions_accounts	
'	orderTypeText = "retail "
'	session("proForm") = false
'	if orderTypeID = 4 or orderTypeID = 6 or orderTypeID = 8 then
'		session("proForm") = true
'		orderTypeText = "pro-form "
'	end if
'	if orderTypeID = 2 then orderTypeText = "request for quote "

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
		
		if isNull(dateCancelled) then
			pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
			else
				pageInfoDeleteHtml = "<img src='../images/system/icon_ex.gif' width='14' height='12'>&nbsp;<font color='#990000'>This order was cancelled on " & dateCancelled & "&nbsp;&nbsp;&nbsp;"
		end if
		else ' orderID = 0 : new record
			extraTitle = "New Order "
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b><font class='fontMed'>Adding a new " & orderTypeText & pageSingle & "</font></b>"
			if accountType = 2 then ' group leader
				pageInfo = pageInfo & "<b>&nbsp;for group leader <a href='leaders_edit.asp?ID=" & ID & "' class='linkMed'>" & session("memberName") & "</b></a><br>"
				else
					pageInfo = pageInfo & "<b>&nbsp;for <a href='customers_edit.asp?ID=" & ID & "' class='linkMed'>" & session("memberName") & "</b></a><br>"
			end if
			displayOrderHtml = ""
			backOrderItemHtml = ""
			dropShipItemHtml = ""
			pageInfoDeleteHtml = ""
			
			if urlGroupCode <> "" then ' pre-populate the order
				groupCode = urlGroupCode
				subSql = "SELECT info.groupName, info.dateClosed, info.dateCollected, infoInfo.asiCount, infoInfo.oasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount, "
				subSql = subSql & "infoInfo.aspAsiCount, infoInfo.aspOasiCount "
				subSql = subSql & " FROM log.info INNER JOIN log.infoInfo ON info.logID=infoInfo.logID WHERE groupCode=" & groupCode
'				Response.Write("<br>SQL=" & SQL )
'				Response.Flush
				rsDB.Open subSql, logConn,1,1
				if not rsDB.bof and not rsDB.eof then
					
'					+++++	Counts display only - not editable - Calculated thru admin/tools_recalc.asp routine			
					asiCount = rsDB("asiCount")
					oasiCount = rsDB("oasiCount")
					aspAsiCount = rsDB("aspAsiCount")
					aspOasiCount = rsDB("aspOasiCount")
					tripleCount = 0
					doubleCount = 0
'					+++++	Convert ASI's and OASI's to use doubles
'					if asiCount > 0 and oasiCount > 0 then ' create double count
'						if asiCount > oasiCount then
'							doubleCount = oasiCount
'							asiCount = asiCount - oasiCount	
'							oasiCount = 0					
'							else
'								if oasiCount > asiCount then
'									doubleCount = asiCount
'									oasiCount = oasiCount - asiCount
'									asiCount = 0
'									else ' asiCount = oasiCount				
'										doubleCount = asiCount
'										asiCount = 0
'										oasiCount = 0
'								end if
'						end if
'					end if
					countUsers = asiCount + oasiCount + aspAsiCount + aspOasiCount
'jwdt					if countUsers > 2 then 'triples
'jwdt						tripleCount = countUsers\3
'jwdt						countUsers = countUsers Mod 3
'jwdt					end if
'jwdt					if countUsers > 1 then 'doubles
'jwdt						doubleUsers = 1
'jwdt						countUsers = countUsers - 2
'jwdt					end if
					aUsers=asiCount: oUsers=oasiCount: aaUsers=aspAsiCount: aoUsers=aspOasiCount: tUsers=(tripleCount*3)+(doubleCount*2)
					if tUsers > 0 then
						if aUsers > tUsers then
							aUsers = aUsers - tUsers
							tUsers=0
						else
							tUsers = tUsers - aUsers
							aUsers = 0
						end if
						if oUsers > tUsers then
							oUsers = oUsers - tUsers
							tUsers=0
						else
							tUsers = tUsers - oUsers
							oUsers = 0
						end if
						if aaUsers > tUsers then
							aaUsers = aaUsers - tUsers
							tUsers=0
						else
							tUsers = tUsers - aaUsers
							aaUsers = 0
						end if
						if aoUsers > tUsers then
							aoUsers = aoUsers - tUsers
							tUsers=0
						else
							tUsers = tUsers - aoUsers
							aoUsers = 0
						end if
					end if
					

'	***** REMOVING ALL ASSET REFERENCES UNTIL ASSET IS READY FOR TO USE AGAIN *** 2017/10/20 MC
					'assetCount = rsDB("assetCount")
					'assetTaskCount = rsDB("assetTaskCount")
					'assetPosCount = rsDB("assetPosCount")
'	***** REMOVING ALL ASSET REFERENCES UNTIL ASSET IS READY FOR TO USE AGAIN *** 2017/10/20 MC
					
'					+++++	Get 360 focal group record count info
					evaluatorCount = getEvaluatorCount(groupCode,0) ' functions_extras
'					-1 = not a 360 group, 0 = valid 360 feedback group; no
					if not isNumeric(evaluatorCount) or evaluatorCount < 0 then evaluatorCount = 0
					aspEvalCount = getAspEvaluatorCount(groupCode,0) ' functions_extras
'					-1 = not a 360 group, 0 = valid 360 feedback group; no
					if not isNumeric(aspEvalCount) or aspEvalCount < 0 then aspEvalCount = 0

					double360Count = 0
					eCount=evaluatorCount: aeCount=aspEvalCount
					countEval = eCount + aeCount
'jwdt					if countEval >= 2 then 'doubles
'jwdt						double360Count = double360Count\2
'jwdt						countEval = countEval Mod 2
'jwdt					end if
					tEval=double360Count*2
					if tEval > 0 then
						if eCount > tEval then
							eCount = eCount - tEval
							tEval=0
						else
							tEval = tEval - eCount
							eCount = 0
						end if
						if aeCount > tEval then
							aeCount = aeCount - tEval
							tEval=0
						else
							tEval = tEval - aeCount
							aeCount = 0
						end if
					end if
					
'					++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'					+++++	dim prices(5,x) array for pricing 
'					+++++	schedule set in ssi/functions_accounts
'					+++++	prices() needed by inventoryToCart() function
'					++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'					+++++	Add ASI,OASI,Double,ASSET and starter kit items to cart system		
'					allDigitalOrder = inventoryToCart(orderTypeID,asiCount,oasiCount,doubleCount,assetCount,evaluatorCount,false,aspAsiCount,aspOasiCount,aspEvalCount,tripleCount,double360Count) ' functions_accounts

'	***** REMOVING ALL ASSET REFERENCES UNTIL ASSET IS READY FOR TO USE AGAIN *** 2017/10/20 MC
					'allDigitalOrder = inventoryToCart(orderTypeID,aCount,oCount,doubleCount,assetCount,assetTaskCount,assetPosCount,eCount,false,aaCount,aoCount,aeCount,tripleCount,double360Count) ' functions_accounts
'	***** REMOVING ALL ASSET REFERENCES UNTIL ASSET IS READY FOR TO USE AGAIN *** 2017/10/20 MC

					allDigitalOrder = inventoryToCart(orderTypeID,aCount,oCount,doubleCount,0,0,0,eCount,false,aaCount,aoCount,aeCount,tripleCount,double360Count) ' functions_accounts
					
					dateClosed = rsDB("dateClosed")
					comments = rsDB("groupName") & " group #" & groupCode & chr(13) & "Group " & groupCode & " was opened on " & rsDB("dateCollected") & " and closed on " & rsDB("dateClosed")
					rsDB.close
				end if
			end if ' urlGroupCode <> ""
	end if
	
	pageInfoSaveHtml = "&nbsp;"'<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>&nbsp;&nbsp;&nbsp;"
	
'	shipMethodID = 2 ' UPS ground ' checkNull(shipMethodID,"num")
	if allDigitalOrder then shipMethodID = 12 ' digital ' checkNull(shipMethodID,"num")
	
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
			rsDB.cursorLocation = 3
			rsDB.Open "records.orders",recordsConn ,1,3 ' to orderHistory table
			rsDB.Addnew
			fillDefaultValueTinyInt(rsDB)
			rsDB("ID") = ID ' account holder ID
			rsDB("timeAdded") = Time()
			rsDB("dateAdded") = Date()
			rsDB.update
			orderID = rsDB("orderID")' get new order number (auto num)
			response.write(orderID)
			rsDB.close
		end if

'		Save order info to database		
		rsDB.open "SELECT orders.* FROM records.orders WHERE orderID=" & orderID, recordsConn,1,3
		
		rsDB("orderTypeID") = orderTypeID
		rsDB("groupCode") = groupCode
		rsDB("allDigitalOrder") = allDigitalOrder

		rsDB("invoiceTotal") = checkNull(invoiceTotal,"num")
		rsDB("subTotal") = checkNull(subTotal,"num")
		rsDB("itemsWholesaleTotal") = checkNull(itemsWholesaleTotal,"num")
		rsDB("shipCostTotal") = checkNull(shipCostTotal,"num")
		rsDB("salesTax") = checkNull(salesTax,"num")
		rsDB("shipWeight") = checkNull(shipWeight,"longInt")' grams
		
		rsDB("shipMethodID") = checkNull(shipMethodID,"num")
'		rsDB("shipDate") = shipDate
		rsDB("shipDate") = NULL
		rsDB("shipNum") = shipNum
		
		rsDB("poNum") = poNum
		rsDB("orderMethodID") = orderMethodID
'		rsDB("comments") = comments
		rsDB("checkNum") = checkNum
				
		rsDB("adjAmount") = adjAmount
		rsDB("adjText") = adjText
		
		rsDB("discountPercent") = discountPercent
		rsDB("discountName") = discountName
		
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
			if session("itemID" & c ) <> "" then ' item in cart - prepare to save
'				check for item in existing order in database
				rsDB.Open "SELECT orderDetails.* FROM records.orderDetails WHERE orderID=" & orderID & " AND itemID=" & session("itemID" & c ),recordsConn,1,3
				if not rsDB.BOF and not rsDB.EOF then ' item exists in order already
					if isNull(shipDate) then ' update the item price if the orderTypeID has changed
						rsDB("itemPrice") = session("itemPrice" & c ) ' update order details to new quantity
						rsDB.update						
					end if
					
					if rsDB("itemQuantity") <> session("itemQ" & c ) then ' different quantity
						qDifference = rsDB("itemQuantity") - session("itemQ" & c )' get difference
						rsDB("itemQuantity") = session("itemQ" & c ) ' update order details to new quantity
						rsDB.update
						if application("stockSystem") <> "noTrack" then' adjust stock
							rsDB.close
							rsDB.Open "SELECT items.* FROM items WHERE itemID=" & session("itemID" & c ), productsConn , 1,3
							if not rsDB.BOF and not rsDB.EOF then
								itemStock = rsDB("itemStock") + qDifference' add or remove item quantity
								rsDB("itemStock") = itemStock
								rsDB.update
							end if
						end if ' application("stockSystem") <> "noTrack"
					end if ' rsDB("itemQuantity") <> session("itemQ" & c )
					rsDB.close
					
					else ' this item not in order details yet - add it
						rsDB.close
			'			rsDB.Open "SELECT items.itemName, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.itemPrice6, items.clearancePrice, items.clearanceItem, items.activeRecord, items.itemStock, items.shipCost, items.itemWholesaleCost, items.itemWeight FROM items WHERE itemID=" & session("itemID" & c ), productsConn,1,3
						rsDB.Open "SELECT items.* FROM products.items WHERE itemID=" & session("itemID" & c ), productsConn,1,3
						if not rsDB.BOF and not rsDB.EOF then
							itemName = checkNull(rsDB("itemName"),50)
							shipCost = checkNull(rsDB("shipCost"),"num")
							itemWeight = checkNull(rsDB("itemWeight"),"int")' grams
							itemWholesaleCost = checkNull(rsDB("itemWholesaleCost"),"num")
				'			orderTypes(1,0) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
				'			orderTypes(1,1) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
				'			orderTypes(1,2) = currencyTest(rsDB("itemPrice2")) ' functions_record_display
				'			orderTypes(1,3) = currencyTest(rsDB("itemPrice3")) ' functions_record_display
				'			orderTypes(1,4) = currencyTest(rsDB("itemPrice4")) ' functions_record_display
				'			orderTypes(1,5) = currencyTest(rsDB("itemPrice5")) ' functions_record_display
				'			orderTypes(1,6) = currencyTest(rsDB("itemPrice6")) ' functions_record_display
					
				'			Remove items from stock
							if application("stockSystem") <> "noTrack" then
								itemStock = rsDB("itemStock") - session("itemQ" & c )
								rsDB("itemStock") = itemStock
							end if
							rsDB.Update
							itemCount = itemCount + session("itemQ" & c ) ' total number of items in order - used for perItem shipping method
						
						'	itemPrice = getPrice(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))'  ../ssi/functions_products 
						
				'			itemPrice = 0
				'			if isNumeric(orderTypes(1,orderTypeID)) then itemPrice = cDbl(orderTypes(1,orderTypeID)) ' orderTypes set in ssi/functions_accounts
						
						end if
						rsDB.close

						rsDB.Open "records.orderDetails", recordsConn, 1, 3 ' save to orderDetails table
						rsDB.AddNew
						rsDB("orderID") = orderID
						rsDB("itemID") = session("itemID" & c )
						rsDB("itemName") = itemName
						rsDB("itemQuantity") = session("itemQ" & c )
						rsDB("itemPrice") = session("itemPrice" & c)
'						rsDB("itemPrice") = itemPrice
						rsDB("itemWholesaleCost") = itemWholesaleCost
						rsDB("shipCost") = shipCost
						rsDB("itemWeight") = itemWeight ' grams
						rsDB.Update
						rsDB.Close
				end if ' not rsDB.BOF and not rsDB.EOF
				
			end if ' session("itemID" & c ) <> ""		
		next
		
		if task = "saveOrder" then
			set rsDB = Nothing
			if newRecord then
				countOrder = true
				if countOrder then ' stats being used for orders
				'	++++++++++++++++++++++++++++++++++++++++++++++++++++
				'	+++++	stats web counter component    +++++++++++
				'	+++++	order counter
				'	+++++	stats tracker ver 4.0 : 3/6/2006

				'	statsPath = Server.MapPath("/_private/stats.mdb")
				'	statsConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & statsPath & ";"
						
					Set rsDB = Server.CreateObject("ADODB.Recordset")
					Set rsDB2 = Server.CreateObject("ADODB.Recordset")
									
				'	+++++++++++ Save stats request info to stats.mdb  +++++++++++++
					SQL = "SELECT stats.* FROM stats.stats WHERE ID=1"
					rsDB.CursorLocation = 3
					rsDB.Open SQL,statsConn,1,3' statsConn in ssi/dbconn.asp
					if not rsDB.BOF and not rsDB.EOF then
						currentDate = rsDB("currentDate")
						
						rsDB("totalRecord1") = rsDB("totalRecord1") + 1
	'					Update proform count also
						if session("proForm") then rsDB("totalRecord2") = rsDB("totalRecord2") + 1
						
						rsDB.Update
										
						SQL = "SELECT monthlyData.record1,monthlyData.record2,monthID FROM stats.monthlyData WHERE statDate='" & year(currentDate) & "-" & month(currentDate) & "-01'"
						rsDB2.Open SQL,statsConn,1,3
						if not rsDB2.BOF and not rsDB2.EOF then
							record1 = rsDB2("record1")
							if not isNumeric(record1) then record1 = 0
							rsDB2("record1") = record1 + 1
							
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
'				Response.Redirect( frameName & "_display.asp?task=emailOrder&newRecord=true&orderID=" & orderID)
'				Response.Redirect( frameName & "_display.asp?newRecord=true&orderID=" & orderID)

				'response.write("invoiceCreated")
				response.end
				else
					Response.Redirect( frameName & "_display.asp?orderID=" & orderID)
			end if
		end if

	end if' Request.Form("saveOrder") = "true"

	'get adminNotes from Log
	
	if isNull(groupCode) or groupCode = 0 or groupCode = "" or not isNumeric(groupCode) then
		adminNotes = ""
	else
		SQL = "SELECT infoInfo.adminNotes FROM log.info INNER JOIN log.infoInfo ON info.logID=infoInfo.logID WHERE groupCode=" & groupCode
		rsDB.Open SQL, logConn,1,1
		if not rsDB.bof and not rsDB.eof then
			adminNotes = rsDB("adminNotes")
		end if
		rsDB.Close
	end if

	makeApaymentLink = "&nbsp;<img src='../images/nav_dot.gif'>&nbsp;<a href=""javascript:openPopupWindow('orders_pay.asp?orderEdit=true&orderID=" & orderID & "',540,320);"" class='linkMed'>Make a Credit Card payment</a>"
	if orderID = 0 then makeApaymentLink = "&nbsp;&nbsp;&nbsp;&nbsp;<a href=""javascript:openPopupWindow('orders_pay.asp?orderEdit=true&orderID=" & orderID & "&invoiceTotal=" & invoiceTotal & "&ID=" & ID & "',540,320);"" class='linkMed'>Make a Credit Card payment</a>"
	if isDate(datePaid) then makeApaymentLink = ""
	
	if orderID > 0 then sendShipEmailHtml = "&nbsp;&nbsp;<a href='../admin/" & frameName & "_ship.asp?orderID=" & orderID & "' class='formFieldLink'><img src='../images/system/icon_system_emailer_send.gif' width='18' height='18' border='0'>&nbsp;Send shipping info to Customer</a>"
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"



	
%>
