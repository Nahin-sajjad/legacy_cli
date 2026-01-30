<%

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
	dim aUsers, oUsers, aaUsers, aoUsers, tUsers
	dim eCount, aeCount, tEval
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

'	Check for gc for a new order - ASI specific
	urlGroupCode = Request.QueryString("gc")
	if isNumeric(urlGroupCode) and urlGroupCode <> "" then urlGroupCode = cInt(urlGroupCode)

	'accountType = getAccountType(ID) ' functions_accounts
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
		orderTypeID = checkNull(Request.Form("orderTypeID"),"int")		
'		Response.Write("<br>orderTypeID=" & orderTypeID)

		for c = 1 to application("cartSize")
			session("itemID" & c ) = Request.Form("itemID" & c)' set up to use getInvoiceTotals
			session("itemNum" & c ) = Request.Form("itemNum" & c)
			session("itemName" & c ) = Request.Form("itemName" & c)
			session("itemQ" & c ) = checkNull(Request.Form("itemQty" & c),"num")
			
'			Get proper itemPrice determined by orderTypeID
			session("itemPrice" & c) = 0 ' default
			if session("itemID" & c ) <> "" and isNumeric(session("itemID" & c )) then 
				rsDB.Open "SELECT items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.itemPrice6 FROM products.items WHERE itemID=" & session("itemID" & c ), productsConn,1,3
				if not rsDB.EOF and not rsDB.BOF then ' find product from itemNum
					orderTypes(1,0) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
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
		shipDate = checkNull(Request.Form("shipDate"),"date")
		
		shipMethodID = checkNull(Request.Form("shipMethodID"),"num")
'		if isNumeric(shipMethodID) then shipMethodID = cInt(shipMethodID)' for drop down menu select
		if shipMethodID = 6 and isNull(shipDate) then shipDate = date() ' picked up in person / no ship date entered
		
		shipNum = checkNull(Request.Form("shipNum"),20)' tracking #

'		Order info and discounts
		poNum = checkNull(Request.Form("poNum"),15)
		orderTypeID = checkNull(Request.Form("orderTypeID"),"int")
		groupCode = checkNull(Request.Form("groupCode"),"int")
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
'    Response.Write item & ": " & Request.Form(item) & "<BR />"
'Next

'	response.end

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

	if task = "deleteAssessment" then
		deleteAssessment = Request.Form("deleteAssessments")
		if deleteAssessment <> "" then
			deletedAsmtsArr = Split(deleteAssessment,",")
			for i = 0 to uBound(deletedAsmtsArr)
				'response.write("deletedAsmtsArr(i)= " & deletedAsmtsArr(i) & "<br />")
				strLength = len( deletedAsmtsArr(i) )
				'response.write("strLength= " & strLength & "<br />")
				d1Position = inStr( deletedAsmtsArr(i), "|" )
				d2Position = inStr( deletedAsmtsArr(i), ";" )
				'response.write("d1Position= " & d1Position & "</br>")
				deletedInvId = left( deletedAsmtsArr(i),d1Position - 1 )			
				'response.write("<br />deletedInvId= " & deletedInvId & "<br /><br />")

				'response.write("d2Position= " & d2Position & "<br />")
				delLblVer = mid( deletedAsmtsArr(i),d2Position+1,strLength )
				'response.write("<br />delLblVer= " & delLblVer & "<br /><br />")
				sizeOfLbl = len(delLblVer)
				sizeOfId = len(deletedInvId)
				sizeOfItemId = (strLength - (sizeOfLbl + sizeOfId))-2

				itemID = mid( deletedAsmtsArr(i),d1Position+1,sizeOfItemId)
				'response.write("itemID= " & itemID & "<br /><br />")

				'response.end

				rsDB.Open "DELETE FROM records.orderassessments WHERE orderassessments.invID = " & deletedInvId & " " , recordsConn,1,3

				rsDB.open "SELECT orderdetails.orderDetailID, orderdetails.itemQuantity, orderdetails.itemPrice FROM records.orderdetails WHERE orderID=" & orderID & " AND itemID=" & itemID & " " , recordsConn,1,3
				curItemPrice = cInt( rsDB("itemPrice") )
				orderDetailID = rsDB("orderDetailID")
				oldItemQty = rsDB("itemQuantity")
				'response.write( "itemQuantity=" & oldItemQty & "<br />")
				newItemQty = oldItemQty - 1
				'response.write( "newItemQty=" & newItemQty & "<br />")
				rsDB("itemQuantity") = newItemQty
				rsDB.Update
				rsDB.Close

				rsDB.open "SELECT orders.invoiceTotal, orders.subTotal FROM records.orders WHERE orderID=" & orderID & " " , recordsConn,1,3
				oldInvoiceTotal = cInt( rsDB("invoiceTotal") )
				'response.write("oldInvoiceTotal=" & oldInvoiceTotal & "<br />")
				oldSubTotal =cInt( rsDB("subTotal") )
				'response.write("oldSubTotal=" & oldSubTotal & "<br />")
				'response.end
				rsDB("subTotal") = oldSubTotal - curItemPrice
				rsDB("invoiceTotal") = oldInvoiceTotal - curItemPrice
				rsDB.Update
				rsDB.Close

				if ( newItemQty = 0 ) then 'there are no more of this Assessment type on the order so remove the row
					rsDB.Open "DELETE FROM records.orderdetails WHERE orderdetails.orderDetailID = " & orderDetailID & " " , recordsConn,1,3
				end if


'				****** deactivate record from group log ******
				
				if (delLblVer = "13R" OR delLblVer = "13AR" OR delLblVer = "13O" OR delLblVer = "13AO" OR delLblVer = "13EF" OR delLblVer = "13EM" OR delLblVer = "13AEF" OR delLblVer = "13AEM") then ' non-ASSET record
					SQL = "SELECT contact.activeRecord, contact.dateDeleted, contact.deletedByAdminID FROM instruments.contact WHERE ID = " & deletedInvId
					rsDB.Open SQL, instConn, 1, 3
				else 'ASSET record
					SQL = "SELECT contact.activeRecord, contact.dateDeleted, contact.deletedByAdminID FROM asset.contact WHERE ID = " & deletedInvId
					rsDB.Open SQL, assetConn, 1, 3
				end if

				if not rsDB.BOF and not rsDB.EOF then
'					De-Activate record - Do not set groupCode to 0
'					Leave dateUpdated as it is
					rsDB("activeRecord") = false
					rsDB("dateDeleted") = date()					
					rsDB("deletedByAdminID") = session("adminID")
					rsDB.Update
					rsDB.Close
				
				end if ' if not rsDB.BOF and not rsDB.EOF then

'				****** end deactivate record from group log ******

			Next
		end if
		Response.Redirect( frameName & "_edit.asp?ID=" & ID & "&orderID=" & orderID)
	end if
		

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
		
		displayOrderHtml = "<img src='../images/system/icon_system_" & frameName & "_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:document.editForm.action='" & frameName & "_edit.asp?task=saveOrder&subTask=displayInvoice&orderID=" & orderID & "&ID=" & ID & "';document.editForm.submit();"" class='linkMed'>Display the invoice for this order</a>&nbsp;&nbsp;&nbsp;"
		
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
				subSql = "SELECT info.groupName, info.dateClosed, info.dateCollected, infoInfo.asiCount, infoInfo.oasiCount, infoInfo.assetCount, "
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
					
					assetCount = rsDB("assetCount")
					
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
					allDigitalOrder = inventoryToCart(orderTypeID, aCount, oCount, doubleCount, assetCount, 0, 0, eCount, false, aaCount, aoCount, aeCount, tripleCount, double360Count) ' functions_accounts
					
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
		rsDB("shipDate") = shipDate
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
					Response.Redirect( frameName & "_display.asp?newRecord=true&orderID=" & orderID)
				else if request.querystring("subTask") = "displayInvoice" then
					Response.Redirect( frameName & "_display.asp?orderID=" & orderID)
				else
					'Response.Redirect( frameName & "_display.asp?orderID=" & orderID)
					Response.Redirect( frameName & "_edit.asp?ID=" & ID & "&orderID=" & orderID)
				end if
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
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<!--<script src="/Scripts/jquery/js/jquery-3.2.1.min.js"></script>-->
<script language="JavaScript">
<!--
	function textCounter(field, countfield, maxlimit) {
		if (field.value.length > maxlimit) {
			field.value = field.value.substring(0, maxlimit);
			} else {
				countfield.value = maxlimit - field.value.length;
				}
		} // textCounter
		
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
			discountPercent = "";
			discountDollars = "0";
/*			alert("Please enter a dollar amount to convert to a percentage.");
			form.discountDollars.focus();
			form.discountDollars.select();
			return;
*/			}

		if ( (discountDollars != "") && (discountDollars >= .10) ) { //dollar amount filled in - calculate percent
			var thePercent = parseFloat((discountDollars/<%=subTotal%>)*100,2);
			form.discountPercent.value = thePercent;
//			form.itemWeightLbs2.value = "";
			}

		if ( discountDollars < .10 && discountDollars > 0 ) {
				alert("Please enter a dollar amount greater than $0.10.");
				//form.discountDollars.focus();
				//form.discountDollars.select();
				//return;
					} 

		if ( discountDollars == "0") {
			form.discountPercent.value = 0;
				return;
					}		
					
	} // function dollarsToPercent() 
	
	function findItem(subType,subPos) {
		if ( subType=='true') {
			var subOT = document.editForm.orderTypeID.options[document.editForm.orderTypeID.selectedIndex].value;
			} else {
				var subOT = document.editForm.orderTypeID.value;
				}
				
		openPopupWindow('orders_item_lookup.asp?ot=' + subOT + '&itemPosition=' + subPos,400,660);
		
		} //
//-->

	function deleteAssessment() {
		if (confirm("You are about to remove the selected Assessment(s) from this order.\n\nDoing so will also deactivate and remove the Assessment(s) from the group leader's group.\n\nDo you wish to proceed?")) {
			document.editForm.action="<%=frameName%>_edit.asp?task=deleteAssessment&orderID=<%=orderID%>&ID=<%=ID%>;"
			document.editForm.submit();
			}
		}// Assessment()

</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
</style>

</head>

<body onLoad="onLoadFunctions();" leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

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
<input type='hidden' name='dateClosed' value='<%=dateClosed%>'>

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
				rsDB.Open "SELECT items.itemNum, items.itemName, items.activeRecord, items.itemStock, items.itemWholesaleCost, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.itemPrice6, items.clearancePrice, items.clearanceItem FROM products.items WHERE itemID=" & session("itemID" & c ), productsConn,0,1
				if not rsDB.EOF and not rsDB.BOF then' products found
					itemID = session("itemID" & c )
					itemNum = rsDB("itemNum")
					itemName = rsDB("itemName")

					if not isNull(itemNum) then itemNum = left(itemNum,15)
				'	itemNumLink = "<a href='../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "' target='_blank' class='tableLink'>" & itemNum & "</a>"
					itemNumLink = "<a href=""javascript:openPopupWindow('../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "',600,800);"" class='tableLink'>" & itemNum & "</a>"
					
					if isNull(itemName) then itemName = "No name found"
					itemName = left(itemName,50)
					if not CBool(rsDB("activeRecord")) then itemName = "<strike>" & itemName & "</strike>"
				'	itemNameLink = "<a href='../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "' class='tableLink'>" & itemName & "</a>"
					itemNameLink = "<a href=""javascript:openPopupWindow('../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "',600,800);"" class='tableLink'>" & itemName & "</a>"
						
				'	previewLink = "<a href='../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "' class='tableLink'><img src='../images/system/icon_preview.gif' width='18' height='18' border='0'></a>"
					previewLink = "<a href=""javascript:openPopupWindow('../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "',600,800);"" class='tableLink'><img src='../images/system/icon_preview.gif' width='18' height='18' border='0'></a>"
						
					activeRecordLink = "&nbsp;"
					if CBool(rsDB("activeRecord")) then activeRecordLink = "<img src='../images/system/icon_check.gif' width='18' height='18'>"
					
					itemWholesaleCost = currencyTest(rsDB("itemWholesaleCost")) '  ../ssi/functions_formatting
					orderTypes(1,0) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
					orderTypes(1,1) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
					orderTypes(1,2) = currencyTest(rsDB("itemPrice2")) ' functions_record_display
					orderTypes(1,3) = currencyTest(rsDB("itemPrice3")) ' functions_record_display
					orderTypes(1,4) = currencyTest(rsDB("itemPrice4")) ' functions_record_display
					orderTypes(1,5) = currencyTest(rsDB("itemPrice5")) ' functions_record_display
					orderTypes(1,6) = currencyTest(rsDB("itemPrice6")) ' functions_record_display
					
					itemPrice = 0
					if isNumeric(orderTypes(1,orderTypeID)) then itemPrice = cDbl(orderTypes(1,orderTypeID))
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
'		Response.Write("<tr class='tableFont'><td align='right' colspan='" & colSpan-1 & "'>Taxable total:&nbsp;</td>" & chr(10))
		Response.Write("<tr class='tableFont'><td align='right' colspan='" & colSpan-1 & "'>Subtotal:&nbsp;</td>" & chr(10))
		Response.Write("<td align='right' colspan='1'>" & currencyTest(taxableTotal) & "&nbsp;</td>" & chr(10)) '  ../ssi/functions_formatting

'		sales tax		
		if salesTax > 0 then ' set by getInvoiceTotals()
			Response.Write("<tr class='tableFont'><td align='right' colspan='" & colSpan-1 & "'>" & salesTaxHtml & "</td>" & chr(10))
			Response.Write("<td align='right' colspan='1'>" & currencyTest(salesTax) & "&nbsp;</td>" & chr(10)) '  ../ssi/functions_formatting
		end if

'		shipping  ' set by getInvoiceTotals - ../ssi/functions_products
		Response.Write("<tr class='tableFont'><td align='right' colspan='" & colSpan-1 & "'>" & shippingInfoHtml & "</td>" & chr(10))
		Response.Write("<td align='right' colspan='1'>" & currencyTest(shipCostTotal) & "&nbsp;</td>" & chr(10)) '  ../ssi/functions_formatting
                On Error Resume Next
		theSubTotal = subTotal - round((subTotal * discountPercent),2) + salesTax + shipCostTotal
		On Error Goto 0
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
'		Response.Write("<tr class='tableFont'><td height='20' align='right' colspan='" & colSpan-1 & "'>Order total:&nbsp;</td>" & chr(10))
		Response.Write("<tr class='tableFont'><td height='20' align='right' colspan='" & colSpan-1 & "'>Total Due:&nbsp;</td>" & chr(10))
		Response.Write("<td align='right' colspan='1'>" & currencyTest(invoiceTotal) & "&nbsp;</td>" & chr(10)) '  ../ssi/functions_formatting
		
%>
		<td colspan='<%=colSpan%>'>&nbsp;</td>
	</tr><!--
  <tr>
    <td colspan='<%=colSpan%>'><%if session("proForm") then Response.Write("<font class='fontSmall'>&nbsp;*&nbsp;<font color='#cc9933'>Pro-form prices will be applied to this order.</font></font></td><br>")%></td>
  </tr>-->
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
	  <tr>
	    <td colspan='<%=colSpan%>' align='center'>&nbsp;<br><input onClick="document.editForm.action='<%=frameName%>_edit.asp?task=saveOrder&orderID=<%=orderID%>&ID=<%=ID%>';document.editForm.submit();" type="button" class='submit' style="width: 100%;" name='submit1' value='Save Changes' style="width: 100%;"><br>&nbsp;</td>
	  </tr>

  <tr class='heading2'>
	<td colspan='<%=colSpan%>' height='22'><%=extraTitle%>Information And Discounts</td>
  </tr>
<%	if orderID > 0 then %>
		<tr>
		  <td colspan='<%=colSpan%>' height='22'>This order was created on <% response.write(formatDateTime(dateAdded,vbShortDate))%> and was last updated on <% response.write(formatDateTime(dateUpdated,vbShortDate))%>.</td>
		</tr>
        
		<input type='hidden' name="dateAdded" value="<%=dateAdded%>">
  		<input type='hidden' name="dateUpdated" value="<%=dateUpdated%>">
<%	end if	%>
  <tr>
    <td colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
    <tr class='formField'>
      <td height='22' valign="top">&nbsp;<b>Admin Notes:</b></td><td style="border:1px solid #cccccc; padding:5px;" class="fontMed"><%=adminNotes%><br><span  class="linkSmall">[<a href='log_edit.asp?gc=<%=groupCode%>'>edit this note in the group log</a>]</span></td>
    </tr>

    <tr class='formField'>
      <td height='22' valign="top" style="padding-top:10px;">&nbsp;<b>Assessments:</b></td>
      <td class="fontMed" style="padding-top:10px;">

<%
		SQL = "SELECT orderassessments.* FROM records.orderassessments WHERE orderID=" & orderID & " ORDER BY ID ASC"
		Set rsDB = Server.CreateObject("ADODB.Recordset")
'		Response.Write("<br>SQL=" & SQL )
		rsDB.Open SQL, recordsConn,1,1
		if not rsDB.BOF and not rsDB.EOF then
			response.write("<div style='display: inline-block; float:left;'><select name='deleteAssessments' multiple size=6>")
			while not rsDB.eof
				response.write("<option value='" & rsDB("invID") & "|" & rsDB("itemID") & ";" & rsDB("lblversion") & "'>")
				response.write( rsDB("invID"))
				response.write( " [" & rsDB("lblversion") & "]")
				response.write("</option>")

				rsDB.MoveNext
			wend
			response.write("</select></div>")
			response.write("<div><small>This order is linked to these Assessments. Removing an Assessment from this list will update the order total accordingly. Additionally, the Assessment will be deactivated in the system and removed from the group leader's group log.<br><br>(Ctrl-Click to select multiple)</small></div>")
			'response.write("<div style='clear:both;'><input type='button' class='submit' name='saveTheOrder' value='Delete Selected' onClick='document.editForm.action=""" & frameName & "_edit.asp?task=deleteAssessment&orderID=" & orderID & "&ID=" & ID & """;document.editForm.submit();'></div>")
			response.write("<div style='clear:both;'><input type='button' class='submit' name='saveTheOrder' value='Delete Selected' onClick='javascript:deleteAssessment()'></div>")

		else
			response.write("This order is not linked to any Assessments.")
		end if
		rsDB.Close
%>
      	
      </td>
    </tr>

  <tr class='formField'>
	<td height='22' style="padding-top:10px;">&nbsp;<b>Order type:</b>&nbsp;</td>
    <td style="padding-top:10px;">
<%	
	noOrderTypeEdit = false
'	if isDate(datePaid) or (orderID > 0) then noOrderTypeEdit = true
	if isDate(datePaid) or isDate(shipDate) then noOrderTypeEdit = true
	
	if noOrderTypeEdit then ' and orderTypeID > 2 ) then ' no edit allowed
	'	Response.Write(getAccountTypeText(orderTypeID) & chr(10)) ' functions_extras
		Response.Write("<input type='hidden' name='orderTypeID' value='" & orderTypeID & "'>")
		Response.Write(orderTypes(0,orderTypeID) & chr(10))
		
		else ' allow drop down menu
		'	call accountTypes("orderTypeID",orderTypeID) ' functions_extras
			Response.Write("<select name='orderTypeID' class='editFormSelectFieldFormat'>" & chr(10))
			Response.Write("  <option value='0'>- Select the type of order</option>" & chr(10))
			for c = 0 to orderTypeCount
				Response.Write("<option value='" & c & "'")
				if cStr(orderTypeID) = cStr(c) then Response.Write(" selected")
				Response.Write(">" & orderTypes(0,c) & "</option>" & chr(10))
			next
			Response.Write("</select>" & chr(10))
	end if
%></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Group Code:&nbsp;</td>
    <td><!--<input type='text' class='editFormTextFormatShort' name="groupCode" value="<%=groupCode%>" size="8"><br>-->


<%
'		Create session("groupMenuHtml") menu variable
'		Loop through groups assigned to this leader
		SQL = "SELECT info.groupCode, info.activeRecord, info.groupName, info.dateClosed FROM log.info WHERE ID=" & ID & " ORDER BY dateClosed ASC, groupCode DESC"
		Set rsDB3 = Server.CreateObject("ADODB.Recordset")
'		Response.Write("<br>SQL=" & SQL )
		rsDB3.Open SQL, logConn,1,1
		if not rsDB3.BOF and not rsDB3.EOF then ' There are franchisees assigned, display them
			session("groupMenuHtml") = "<div>"
		'	session("groupMenuHtml") = session("groupMenuHtml") & "<td>"

			'session("groupMenuHtml") = session("groupMenuHtml") & "<select name='activeGroupCode' onChange=""parent.main2.location='group_menu.asp?mID=" & session("memberID") & "&gc=' + document.newGroup.activeGroupCode.options[document.newGroup.activeGroupCode.selectedIndex].value;parent.nav2.location='nav_leaders.asp';""  id='groupMenuStyle'>" & chr(10)
			session("groupMenuHtml") = session("groupMenuHtml") & "<select name='groupCode' id='groupMenuStyle'>" & chr(10)

			session("groupMenuHtml") = session("groupMenuHtml") & "<option class='groupMenuOptionStyle' value=''  disabled='disabled' selected='selected'>- Select a Group</option>" & chr(10)
				
			while not rsDB3.eof
				extraRecordHtml = ""
				if not CBool(rsDB3("activeRecord")) then extraRecordHtml = " (In-Active)"
				if not isNull(rsDB3("dateClosed")) then extraRecordHtml = extraRecordHtml & " (Closed)"
						
				session("groupMenuHtml") = session("groupMenuHtml") & "<option class='groupMenuOptionStyle' value='" &  rsDB3("groupCode") & "'>Group #" &  rsDB3("groupCode") & " | " & rsDB3("groupName") & extraRecordHtml & "</option>" & chr(10)
				rsDB3.MoveNext
			wend
			
			session("groupMenuHtml") = session("groupMenuHtml") & "</select>" & chr(10)
			session("groupMenuHtml") = session("groupMenuHtml") & "</div>" & chr(10)
			
		end if
'				rsDB.Close
		rsDB3.close
		set rsDB3 = nothing

		response.write(session("groupMenuHtml"))
%>



    </td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Order method:&nbsp;</td>
	<td>
<%
	if orderID = 0 or session("webMasterAccess") then
		if (orderMethodID = 9 or orderMethodID = 10) then
			Response.Write(orderMethods(orderMethodID)) 'auto-bill / group close via RC
			response.write("<input type='hidden' name='orderMethodID' value='" & orderMethodID & "'>")
		else  ' show order method drop down menu - webmaster can always update
			Response.Write("<select name='orderMethodID' class='editFormSelectFieldFormat' onChange='document.editForm.comments.focus();'>" & chr(10))
			Response.Write("  <option value='0'>- Select an order placement method</option>" & chr(10))
			
			for c = 1 to orderMethodCount
				Response.Write("<option value='" & c & "'")
				if cStr(orderMethodID) = cStr(c) then Response.Write(" selected")
				Response.Write(">" & orderMethods(c) & "</option>" & chr(10))
			next
			
			Response.Write("</select>" & chr(10))
		end if
		else
			Response.Write(orderMethods(orderMethodID))
			Response.Write("<input type='hidden' name='orderMethodID' value=' & orderMethodID & '>")
	end if
%>	
	</td>
  </tr>
  <tr>
	<td height='22'>&nbsp;Order comments:&nbsp;<br>&nbsp;&nbsp;<font class='fontSmall'>Characters left:&nbsp;</font><input type="text" style="{ background-color: #ffffff; font-family: arial, helvetica; font-size: 10px; height: 17px; width: 40px; border: #000000; border-style: none; border-width: 1px;}" size="4" maxlength="4" readonly name="charCount1" value="250"></td>
	<td><textarea name="comments" class='editFormTextAreaFormat' rows="5" cols="35" wrap="virtual" maxlength="250" onKeyUp="textCounter(this.form.comments,this.form.charCount1,250)" onKeyDown="textCounter(this.form.comments,this.form.charCount1,250)"><%=comments%></textarea></td>
  </tr>
    
  <tr>
    <td colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width='10' height='6'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;<b>Merchandise discount: %</b></td>
    <td><input type='text' class='editFormTextFormatShort' name="discountPercent" value="<%=discountPercent*100%>" size="8">&nbsp;or $<input type='text' class='editFormTextFormatShort' name="discountDollars" id="discountDollars" value="<%=discountDollars%>" size="8" onBlur='dollarsToPercent();'>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:dollarsToPercent();' class='linkMed'>Calculate percentage</a></td>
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
		if isNull(termsID) then termsID = -1
	    SQL = "SELECT terms.termsID, terms.terms FROM records.terms ORDER BY terms"
		rsDB.Open SQL, recordsConn, 0,1
	    while not rsDB.EOF
			Response.Write("<option value='" & rsDB("termsID") & "'" )
			if cStr(termsID) = cStr(rsDB("termsID")) then Response.Write(" selected") end if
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
    <td><input type='text' class='editFormTextFormatShort' name="shipDate" value="<%=shipDate%>" size="8">&nbsp;<input type='button' class='submit' name='enterShipDate' value='Enter Todays Date' onClick="document.editForm.shipDate.value='<%=date()%>'">&nbsp;<input type='button' class='submit' name='enterShipDate2' value='Enter Date Closed' onClick="document.editForm.shipDate.value='<%=dateClosed%>'"><%=sendShipEmailHtml%></td>
  </tr>
  <tr>
	<td height='22'>&nbsp;Ship method:&nbsp;</td>
	<td><%Response.write(getShipMethodHtml("shipMethodID",shipMethodID,true,true)) ' subShowMenu,subShowAll%>&nbsp;<font class='fontSmall'>(*Method not displayed to clients)</font></td>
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
		  <td>Invoices (Shipped orders) cannot be cancelled</td>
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

<!--
If the order was automatically generated, such as from the daily auto-billing,
or requested by a group leader via the Resource Center group-close, 
we do not want the Admin or anyone else to modify the the Order Items using this table.
Rather, the Admin should adjust the "Included Assessments" from the Select menu above.
-->
<% if (orderMethodID = 9 or orderMethodID = 10) then hideTable = "style='display: none'" %>

<div align='center' <%=hideTable%> ><center>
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
%>


</table>
</center></div>

<% if not isDate(dateCancelled) and not isDate(shipDate) then %>
<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
	  <tr>
	    <td colspan='<%=colSpan%>' align='center'>&nbsp;<br><input onClick="document.editForm.action='<%=frameName%>_edit.asp?task=saveOrder&orderID=<%=orderID%>&ID=<%=ID%>';document.editForm.submit();" type="button" class='submit' style="width: 100%;" name='submit1' value='Save Changes' style="width: 100%;"><br>&nbsp;</td>
	  </tr>
</table>
</center></div>

<%	end if	%>


<%
		colspan = oldColSpan
	end sub
	
	
	sub displayFields (counter,itemID,itemPrice,itemNum,itemName,itemQty)
		Response.Write("<tr>") & chr(10)
		Response.Write("	<input type='hidden' name='itemID" & counter & "' value=""" & itemID & """>" & chr(10))
		Response.Write("	<input type='hidden' name='itemPrice" & counter & "' value=""" & itemPrice & """>" & chr(10))
		if not isDate(dateCancelled) and not isDate(shipDate) then' display item entry fields
			Response.Write("	<td align='center'><input type='text' class='editFormTextFormatItemNum' name='itemNum" & counter & "' value='" & itemNum & "' size='10'></td>" & chr(10))
			Response.Write("	<td><input type='text' class='editFormTextFormatDesc' name='itemName" & counter & "' value=""" & itemName & """ size='40'></td>" & chr(10))
			Response.Write("	<td align='center'><input type='text' class='editFormTextFormatQty' name='itemQty" & counter & "' value=""" & itemQty & """ size='4'></td>" & chr(10))
			Response.Write("	<td align='center'>")
'			if itemID = "" then Response.Write("<input type='button' class='submit' name='find" & counter & "' value='Find Item' onClick=""openPopupWindow('orders_item_lookup.asp?ot=" & orderTypeID & "&itemPosition=" & counter & "',400,660);"">")
			if itemID = "" then ' display Find Item button
				Response.Write("<input type='button' class='submit' name='find" & counter & "' value='Find Item' onClick=""findItem('" & noOrderTypeEdit & "'," & counter & ");"">")
				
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
<script type="text/javascript">
	
function onLoadFunctions() {
	document.editForm.charCount1.value=250-document.editForm.comments.value.length;
	
	var element = document.getElementById('groupMenuStyle');
    element.value = "<%=groupCode%>";
	
	<%=onLoad%>
}

</script>
</body>
</html>