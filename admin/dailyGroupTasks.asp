<%
response.end
Response.Buffer = false		
Server.ScriptTimeout=300 'this table can take a while to load
%>
<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/functions_formatting.asp'-->
<!--#include virtual='/ssi/userInvArchive.asp'-->
<!--#include virtual='/ssi/functions_record_display.asp'-->

<%
	Dim invTypes(10)
	invTypes(0)="13R"
	invTypes(1)="13AR"
	invTypes(2)="13O"
	invTypes(3)="13AO"
	invTypes(4)="13EF"
	invTypes(5)="13EM"
	invTypes(6)="13AEF"
	invTypes(7)="13AEM"
	invTypes(8)="13A"
	invTypes(9)="13PA"
	invTypes(10)="13TA"

%>
<!--#include virtual='/ssi/functions_accounts.asp'-->
<!--#include virtual='/ssi/functions_products.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->
<!--#include virtual='/admin/autoEmails.asp'-->

<%
password = Request.QueryString("p")
if password <> "6s20YM3qVNHKKlkVOHKXjeX6TaFp3yQ3ogZuoDU2YZPdNHpPY2" then
	response.write("wrong p")
	response.end
end if

'dim maxDaysOpen 'max num of days a group can be 
'maxDaysOpen = 30 '
'cutoffDate = DateAdd("d", -daysToDisplay, Date) ' get date of x days ago
'cutoffDate = FormatDateTime(cutoffDate,0)
'response.write("<br><br>cutoffDate:" & cutoffDate)

currentDate = FormatDateTime(Date,0)
'response.write(currentDate & "<br /><br />")

'cutoffDateFormatted = formatDateV2("%Y-%m-%j %g:%i:%s", UDate(cutoffDate))
'response.write("<br><br>cutoffDateFormatted: " & cutoffDateFormatted)

Set rsDB1 = Server.CreateObject("ADODB.Recordset")
Set rsDB = Server.CreateObject("ADODB.Recordset")
' select all open, active groups that have a set "end date"
'SQL = "SELECT info.groupCode, info.dateEnd, info.dateClosed FROM log.info WHERE (info.ActiveRecord = 1) AND (info.dateClosed IS NULL) AND (info.dateEnd IS NOT NULL) AND (info.dateCollected >= '2017-09-15') "
'SQL = "SELECT info.ID, info.groupCode, info.dateCollected, info.dateEnd, info.dateClosed FROM log.info WHERE (info.ActiveRecord = 1) AND (info.dateClosed IS NULL) AND (info.dateEnd IS NOT NULL) AND (info.ID='847') "
groupsToSkip = "2148,"
SQL = "SELECT info.ID, info.groupCode, info.dateEnd, info.dateCollected, info.dateClosed FROM log.info WHERE (info.ActiveRecord = 1) AND (info.dateClosed IS NULL) AND (info.dateEnd IS NOT NULL) AND (info.dateCollected > '2017-10-31') AND "
SQL = SQL & "( (info.groupCode > 1 AND info.groupCode < 9000) OR "
SQL = SQL & "(info.groupCode > 9999) ) AND "
SQL = SQL & "(info.groupCode <> 2148) AND "
SQL = SQL & "(info.groupCode <> 2183) "

'used for testing on specific groups
SQL2 = "SELECT info.ID, info.groupCode, info.dateEnd, info.dateCollected, info.dateClosed FROM log.info WHERE (info.ActiveRecord = 1) AND (info.dateClosed IS NULL) AND (info.dateEnd IS NOT NULL) AND (info.dateCollected > '2017-10-31') AND "
SQL2 = SQL2 & "(info.groupCode = 2457) OR (info.groupCode = 2458)"

i = 0
rsDB1.Open SQL , logConn,1,3
if not rsDB1.EOF and not rsDB1.BOF then' find product from itemNum
	while not rsDB1.EOF

		ReDim Preserve myArr(2,i)

		myArr(0,i) = rsDB1("groupCode")
		gc = rsDB1("groupCode")
		response.write( "<br /><br />groupCode=" & myArr(0,i) & ", ")
		response.write( "gc=" & gc & ", ")

		ID = rsDB1("ID")
		response.write( "ID=" & ID & ", ")

		leaderEmail = getGroupLeaderEmail(ID) ' functions_record_display
		leaderName = getGroupLeaderName(gc,ID) ' functions_record_display

		dateCollected = FormatDateTime(rsDB1("dateCollected"),0)
		response.write( "dateCollected=" & dateCollected & ", ")

		endDate = FormatDateTime(rsDB1("dateEnd"),0)
		response.write( "endDate=" & endDate & ", ")

		numDaysToStartDate =  DateDiff("d",currentDate,dateCollected)
		myArr(2,i) = numDaysToStartDate
		response.write( "numDaysToStartDate=" & myArr(2,i) & "")

		thirtyDayIncrement = (numDaysToStartDate MOD 30)
		response.write(" , thirtyDayIncrement=" & thirtyDayIncrement)

		numDaysToEndDate =  DateDiff("d",currentDate,endDate)
		myArr(1,i) = numDaysToEndDate
		response.write( ", numDaysToEndDate=" & myArr(1,i) & "")

		if numDaysToStartDate <> 0 then 'group was not opened today, continue
			if numDaysToEndDate <= 0 then 'response.write("'execute close group
				response.write(" ||| close group and check for unbilled<br />")
				userInvArchiveSub gc 'remove user inventory tracking data from userInvTmp and userInvTmpDet tables
				dateClosed = date() 'set dateClosed date to current date, thereby rendering the group closed
				rsDB1("dateClosed") = dateClosed
				rsDB1.Update
				'call sendClosedEmail(gc,leaderEmail,leaderName)

				for each c in invTypes
					returnUnbilled = getUnbilled(gc,"",c,0)
					returnUnbilled2 = returnUnbilled2 + returnUnbilled
					response.write("<br />" & c & ")returnUnbilled2 = " & returnUnbilled2 & "<br />")
				Next

				if not returnUnbilled2 >= 1 then
					response.write(" ||| create new invoice<br />")
					call createNewInvoice(gc,ID)
				end if

			else if (numDaysToStartDate MOD 30) = 0 then 'every 30 days we bill the group
				response.write(" ||| bill only<br />")
				call createNewInvoice(gc,ID)
			else
				response.write(" ||| no action taken<br />")
			End If
			End If
		else
			response.write(" ||| group opened today, no action taken<br />")
		end if
		i = i + 1
		rsDB1.MoveNext
	wend
end if
rsDB1.close

function createNewInvoice(groupCode,ID)
	groupCode = cInt(groupCode)
	orderID = 0
	accountType = getLogAccountType(groupCode) ' functions_accounts
	allDigitalOrder = 1 ' default to start with
	'orderTypeID = checkNull(Request.Form("orderTypeID"),"int")		
	orderTypeID = accountType
	'response.write("<br />1 orderTypeID: " & orderTypeID & "<br />")

	'Response.Write("<br />orderTypeID=" & orderTypeID & "<br />")
    adjAmount = ""
    adjText = ""
    appCode = ""
    charCount1 = 250
    checkNum = ""
    comments = ""
    dateCancelled = ""
    dateClosed = ""
    datePaid = ""
    discountDollars = ""
    discountName = ""
    discountPercent = 0

    orderMethodID = 9
    originalDateCancelled = ""
    payMethodID = 1
    poNum = ""
    shipDate = ""
    shipMethodID = "12"
    shipNum = ""
    termsID = 3
    transactionID = ""

    'response.write("<br /><br />")

	For Each c In invTypes

		session("itemID" & c ) = getUnbilled(groupCode,"itemID",c,0)
		response.write("<br />sesh itemID" & c & ": " & session("itemID" & c ) )

		session("itemNum" & c ) = getUnbilled(groupCode,"itemNum",c,0)
		response.write("<br />sesh itemNum" & c & ": " & session("itemNum" & c ) )

		session("itemName" & c ) = getUnbilled(groupCode,"itemName",c,0)
		response.write("<br />sesh itemName" & c & ": " & session("itemName" & c ) )

		session("itemQ" & c ) = getUnbilled(groupCode,"itemQ",c,0)
		response.write("<br />sesh itemQ" & c & ": " & session("itemQ" & c ) )

'		Get proper itemPrice determined by orderTypeID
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
		
	Next


'		Look for Double instruments (ASI's and OASI's)
	doubleUsers = 0 ' default
	asiUsers = session("itemQ" & asiInOrder )
	oasiUsers = session("itemQ" & oasiInOrder )
	
'		Shipping info
'		shipDate = checkNull(Request.Form("shipDate"),"date")
	shipDate = FormatDateTime(Date,vbShortDate)
	
	shipMethodID = checkNull(Request.Form("shipMethodID"),"num")
'		if isNumeric(shipMethodID) then shipMethodID = cInt(shipMethodID)' for drop down menu select
	if shipMethodID = 6 and isNull(shipDate) then shipDate = date() ' picked up in person / no ship date entered
	
	shipNum = checkNull(Request.Form("shipNum"),20)' tracking #

'		Order info and discounts
	poNum = checkNull(Request.Form("poNum"),15)

	rsDB.Open "SELECT info.orderTypeID FROM log.info WHERE groupCode=" & groupCode, logConn,1,3
	if not rsDB.BOF and not rsDB.EOF then
		orderTypeID = rsDB("orderTypeID")
	end if
	rsDB.close
	'orderTypeID = checkNull(Request.Form("orderTypeID"),"int")

	comments = checkNull(Request.Form("comments"),250)
	checkNum = checkNull(Request.Form("checkNum"),15)
			
	discountPercent = checkNull(Request.Form("discountPercent"),"num")
	if isNull(discountPercent) or discountPercent = 0 then ' do not divide by zero
		discountPercent = 0
		else
			discountPercent = discountPercent / 100 ' 25 entered on form should become .25
	end if
	discountName = checkNull(Request.Form("discountName"),100)

	'adjAmount = checkNull(Request.Form("adjAmount"),"num")
	adjAmount = 0
	adjText = checkNull(Request.Form("adjText"),100)

'		Order tracking - payment info
	datePaid = checkNull(Request.Form("datePaid"),"date")
	termsID = 3
	payMethodID = 1
	
	appCode = checkNull(Request.Form("appCode"),20)
	transactionID = checkNull(Request.Form("transactionID"),10)
	if isNull(datePaid) then ' date forgot to be entered - add it
		if appCode <> "0" and appCode <> "" and not isNull(appCode) then datePaid = date()
		if transactionID <> "0" and transactionID <> "" and not isNull(transactionID) then datePaid = date()			
	end if
	originalDateCancelled = checkNull(Request.Form("originalDateCancelled"),"date")
	dateCancelled = checkNull(Request.Form("dateCancelled"),"date")


	displayOrderHtml = ""
	backOrderItemHtml = ""
	dropShipItemHtml = ""
	pageInfoDeleteHtml = ""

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
		countUsers = asiCount + oasiCount + aspAsiCount + aspOasiCount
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
		assetTaskCount = rsDB("assetTaskCount")
		assetPosCount = rsDB("assetPosCount")
		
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
		
		allDigitalOrder = inventoryToCart(orderTypeID,aCount,oCount,doubleCount,assetCount,assetTaskCount,assetPosCount,eCount,false,aaCount,aoCount,aeCount,tripleCount,double360Count) ' functions_accounts
		
		dateClosed = rsDB("dateClosed")
		if isNull(dateClosed) then
			comments = rsDB("groupName") & " group #" & groupCode & chr(13) & "Group " & groupCode & " was opened on " & FormatDateTime(rsDB("dateCollected"),2) & " and closed on [GROUP NOT CLOSED]"
		else
			comments = rsDB("groupName") & " group #" & groupCode & chr(13) & "Group " & groupCode & " was opened on " & FormatDateTime(rsDB("dateCollected"),2) & " and closed on " & FormatDateTime(rsDB("dateClosed"),2)
		end if
		rsDB.close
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

'	Generate shipping costs and info
	shipCostTotal = 0
	shippingText = ""
	shippingInfoHtml = ""
	call getShippingInfo(shipCountry,shipMethodID) ' shipCountry=country code '  ../ssi/functions_accounts

	cancelationButton = "<input type='button' class='submit' name='enterCancelledDate' value='Enter Todays Date' onClick=""document.editForm.dateCancelled.value='" & date() & "'"">"
	if isDate(dateCancelled) then cancelationButton = "<input type='button' class='submit' name='unCancelOrder' value='Un-cancel this order' onClick=""document.editForm.dateCancelled.value='';document.editForm.action='" & frameName & "_edit.asp?task=saveOrder&orderID=" & orderID & "&ID=" & ID & "';document.editForm.submit();"">"
		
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
	'response.write("orderID: " & orderID & "<br />")

'	Generate total for invoice
	invoiceTotalNoShipping = getInvoiceTotalsV2(orderID,orderTypeID) '  ../ssi/functions_accounts
	'response.write("invoiceTotalNoShipping: " & invoiceTotalNoShipping & "<br />")

	invoiceTotal = invoiceTotalNoShipping + shipCostTotal

	'response.write("invoiceTotal: " & invoiceTotal & "<br />")

	rsDB.close

'		Save order info to database		
	rsDB.open "SELECT orders.* FROM records.orders WHERE orderID=" & orderID, recordsConn,1,3
	
	rsDB("orderTypeID") = orderTypeID
	rsDB("groupCode") = groupCode
	rsDB("allDigitalOrder") = 1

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
	'for c = 1 to application("cartSize")
	For Each c In invTypes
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
					rsDB.Open "SELECT items.* FROM products.items WHERE itemID=" & session("itemID" & c ), productsConn,1,3
					if not rsDB.BOF and not rsDB.EOF then
						itemName = checkNull(rsDB("itemName"),50)
						shipCost = checkNull(rsDB("shipCost"),"num")
						itemWeight = 0
						itemWholesaleCost = checkNull(rsDB("itemWholesaleCost"),"num")
				
			'			Remove items from stock
						if application("stockSystem") <> "noTrack" then
							itemStock = rsDB("itemStock") - session("itemQ" & c )
							rsDB("itemStock") = itemStock
						end if
						rsDB.Update
						itemCount = itemCount + session("itemQ" & c ) ' total number of items in order - used for perItem shipping method
										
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
					rsDB("itemWeight") = 0
					rsDB.Update
					rsDB.Close
			end if ' not rsDB.BOF and not rsDB.EOF
			
		end if ' session("itemID" & c ) <> ""		
	next
	
	set rsDB = Nothing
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

	call getUnbilled(gc,"",c,orderID)
	call sendOrderViaEmail(orderID,leaderEmail,invoiceHtml)
	response.write("<br />New invoice created<br />")

end function


































function getUnbilled(groupCode,varToReturn,whichLbl,orderID)
	'response.write("<br />getUnbilledFunction= groupCode: " & groupCode & ", varToReturn: " & varToReturn & "<br />")
	response.write("<br />CALL getUnbilled<br />")
	set rsDB = Server.CreateObject("ADODB.Recordset")
	set rsDBFocal = Server.CreateObject("ADODB.Recordset")

   	Dim rs1,invCurGroupAllArr(),invInvoicedArr(),invUninvoicedArr(),i,j,k,isFound
    Set rs1 = Server.CreateObject("ADODB.Recordset")

'	get all Assessments (non-ASSET) from current group and add to new array
	selectSQL = "SELECT contact.ID, contact.lblVersion, contact.email "
	fromSQL = "FROM instruments.contact "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND activeRecord = 1"
	SQL = selectSQL & fromSQL & whereSQL & orderBy  	
   	i = 0
    rs1.Open SQL, instConn, 0,1
    While Not (rs1.EOF Or rs1.BOF)
		ReDim Preserve invCurGroupAllArr(2,i)
    	invCurGroupAllArr(0,i) = cStr(rs1("ID"))
    	invCurGroupAllArr(1,i) = rs1("lblVersion")
    	invCurGroupAllArr(2,i) = rs1("email")
    	response.write(invCurGroupAllArr(0,i) & "<br>")  	
		i = i + 1
    rs1.MoveNext
    Wend
    rs1.Close
    if i > 0 then invPresent = 1

    'response.write("<br /><br />invPresent: " & invPresent & "<br /><br />")


'	***** REMOVING ALL ASSET REFERENCES UNTIL ASSET IS READY FOR TO USE AGAIN *** 2017/10/20 MC
'	get all ASSET from current group and add to array
	'selectSQL = "SELECT contact.ID, contact.lblVersion, contact.email "
	'fromSQL = "FROM asset.contact "
	'whereSQL = "WHERE contact.groupCode=" & groupCode & " AND activeRecord = 1"
	'SQL = selectSQL & fromSQL & whereSQL & orderBy  	
    'rs1.Open SQL, assetConn, 0,1
    'While Not (rs1.EOF Or rs1.BOF)
		'ReDim Preserve invCurGroupAllArr(2,i)

		'a = rs1("lblVersion")
		'Select Case a
		  'Case "13A"
		    'assetSuffix = "A"
		  'Case "13PA"
		    'assetSuffix = "PA"
		  'Case "13TA"
		    'assetSuffix = "TA"
		'End Select

    	'invCurGroupAllArr(0,i) = cStr(rs1("ID")) & assetSuffix
    	'invCurGroupAllArr(1,i) = rs1("lblVersion")
    	'invCurGroupAllArr(2,i) = rs1("email")
    	'response.write(invCurGroupAllArr(0,i) & "<br>")  	
		'i = i + 1
    'rs1.MoveNext
    'Wend
    'rs1.Close
'	***** REMOVING ALL ASSET REFERENCES UNTIL ASSET IS READY FOR TO USE AGAIN *** 2017/10/20 MC

'	get all Assessments that have been previously billed and add to new array
   	i = 0
	SQL = "SELECT orderassessments.invID FROM records.orderassessments "
	rs1.Open SQL, recordsConn, 0,1
	ReDim Preserve invInvoicedArr(0)
    While Not (rs1.EOF Or rs1.BOF)
		ReDim Preserve invInvoicedArr(i)
    	invInvoicedArr(i) = cStr(rs1("invID") )
    	'response.write(invInvoicedArr(i) & "<br>")
    	arrayExists = 1 	
		i = i + 1
	rs1.MoveNext
	Wend
    rs1.Close

    if invPresent then
		unbilledCount = 0
		k = 0
		'if not invCurGroupAllArr() then response.end
		For i = 0 To UBound(invCurGroupAllArr,2)
		    isFound = False
		    For j = 0 To UBound(invInvoicedArr)
		        If invCurGroupAllArr(0,i) = invInvoicedArr(j) Then
		            isFound = True
		        End If
		    Next 'j
		    If Not isFound Then
		        'Response.Write invCurGroupAllArr(0,i) & " not found<br />"
				ReDim Preserve invUninvoicedArr(4,k)
				invUninvoicedArr(0,k) = invCurGroupAllArr(0,i) ' ID
				invUninvoicedArr(1,k) = invCurGroupAllArr(1,i) ' lblversion
				invUninvoicedArr(2,k) = invCurGroupAllArr(2,i) ' email (used to check for Doubles/Combo rates)
				k = k + 1
				unbilledCount = unbilledCount + 1
		    else
				'Response.Write invCurGroupAllArr(0,k) & " match<br />"
		    End If
		Next 'i


		lblTypesRows = 10
		dim lblTypes()
		Redim lblTypes(9,lblTypesRows)
		' 	(0=lbl version, 1=Assessment abbreviation, 2=number of unbilled Assessments in this group,
		'	3=itemID (as found in products.items db table), 4=price for a single, 
		'	5=number of assessments * price, 9=full name of Assessment)

		lblTypes(0,0) = "13R"
		lblTypes(1,0) = "ASI"
		lblTypes(2,0) = 0
		lblTypes(3,0) = 1
		lblTypes(9,0) = "Achieving Styles Instrument"

		lblTypes(0,1) = "13O"
		lblTypes(1,1) = "OASI"
		lblTypes(2,1) = 0
		lblTypes(3,1) = 2
		lblTypes(9,1) = "Organizational Achieving Styles Instrument"

		lblTypes(0,2) = "13AR"
		lblTypes(1,2) = "ASP-ASI"
		lblTypes(2,2) = 0
		lblTypes(3,2) = 27
		lblTypes(9,2) = "Aspirational Achieving Styles Instrument"

		lblTypes(0,3) = "13AO"
		lblTypes(1,3) = "ASP-OASI"
		lblTypes(2,3) = 0
		lblTypes(3,3) = 28
		lblTypes(9,3) = "Aspirational Organizational Achieving Styles Instrument"

		lblTypes(0,4) = "13EM"
		lblTypes(1,4) = "360 Eval"
		lblTypes(2,4) = 0
		lblTypes(3,4) = 20
		lblTypes(9,4) = "360 Evaluator Assessment"

		lblTypes(0,5) = "13EF"
		lblTypes(1,5) = "360 Eval"
		lblTypes(2,5) = 0
		lblTypes(3,5) = 20
		lblTypes(9,5) = "360 Evaluator Assessment"

		lblTypes(0,6) = "13AEM"
		lblTypes(1,6) = "360 ASP EVAL"
		lblTypes(2,6) = 0
		lblTypes(3,6) = 29
		lblTypes(9,6) = "360 Aspirational Evaluator Assessment"

		lblTypes(0,7) = "13AEF"
		lblTypes(1,7) = "360 ASP EVAL"
		lblTypes(2,7) = 0
		lblTypes(3,7) = 29
		lblTypes(9,7) = "360 Aspirational Evaluator Assessment"

		lblTypes(0,8) = "13A"
		lblTypes(1,8) = "ASSET"
		lblTypes(2,8) = 0
		lblTypes(3,8) = 4
		lblTypes(9,8) = "Achieving Styles Situational Evaluation Technique"

		lblTypes(0,9) = "13PA"
		lblTypes(1,9) = "POS ASSET"
		lblTypes(2,9) = 0
		lblTypes(3,9) = 4
		lblTypes(9,9) = "Achieving Styles Situational Evaluation Technique"

		lblTypes(0,10) = "13TA"
		lblTypes(1,10) = "TASK ASSET"
		lblTypes(2,10) = 0
		lblTypes(3,10) = 4
		lblTypes(9,10) = "Achieving Styles Situational Evaluation Technique"


		'response.write("unbilled count: " & UBound(invUninvoicedArr,2) + 1 & "<br/>")
		'response.write("unbilled count: " & unbilledCount & "<br/>")

	'	**Determine if ASI & OASI exist in same group. If so, apply discount rate for those Assessments**
		
		' get logID from log.info
		SQL = "SELECT info.logID FROM log.info WHERE groupCode = " & groupCode
		rs1.Open SQL, logConn, 0,1
	    While Not (rs1.EOF Or rs1.BOF)
	    	logID = rs1("logID")
		rs1.MoveNext
		Wend
	    rs1.Close

		SQL = "SELECT infoinfo.asiUsers, infoinfo.oasiUsers FROM log.infoinfo WHERE logID = " & logID
		rs1.Open SQL, logConn, 0,1
	    While Not (rs1.EOF Or rs1.BOF)
	    	asiUsers = rs1("asiUsers")
	    	oasiUsers = rs1("oasiUsers")
		rs1.MoveNext
		Wend
	    rs1.Close

	    if ( asiUsers >= 1 AND oasiUsers >= 1 ) then

		' change itemID for ASI to double rate discount
		lblTypes(3,0) = 35

		' change itemID for OASI to double rate discount
		lblTypes(3,1) = 36

	    end if
	'	End Determine if ASI & OASI


		if  unbilledCount <> 0 then
		'	count number of unbilled Assessments per type
		    For i = 0 To UBound(invUninvoicedArr,2)
			    For j = 0 To lblTypesRows
			    	if (invUninvoicedArr(1,i) = lblTypes(0,j) ) then
			    		lblTypes(2,j) = lblTypes(2,j) + 1
			    	end if
		    	Next
		    Next 'i


	'	get orderTypeID aka billing rate for this group
		SQL = "SELECT info.orderTypeID FROM log.info WHERE groupCode = " & groupCode
	'	response.write(SQL)
		rs1.Open SQL, logConn, 0,1
	    While Not (rs1.EOF Or rs1.BOF)
	    	orderTypeID = rs1("orderTypeID")
		rs1.MoveNext
		Wend
	    rs1.Close
		Select Case orderTypeID
		  Case "1"
		    groupRateType 	= "itemRetailPrice"
		  Case "2"
		    groupRateType 	= "itemPrice2"
		  Case "3"
		    groupRateType 	= "itemPrice3"
		  Case "4"
		    groupRateType 	= "itemPrice4"
		  Case "5"
		    groupRateType 	= "itemPrice5"
		  Case "6"
		    groupRateType 	= "itemPrice6"
		End Select



	    'response.write("<h4>Assessments (all)</h4>")
	    if unbilledCount <> 0 then
	    	'response.end
			'	get price of each Assessment based on billing rate and add it to invUninvoicedArr array for each Assessment
			For i = 0 To UBound(invUninvoicedArr,2)
				For j = 0 To lblTypesRows
					if invUninvoicedArr(1,i) = lblTypes(0,j) then
						SQL = "SELECT items." & groupRateType & ", items.itemID FROM products.items WHERE items.itemID=" & lblTypes(3,j)
						'response.write("<br />" & SQL & "<br />")
						rs1.Open SQL, productsConn, 0,1
					    While Not (rs1.EOF Or rs1.BOF)
					    	invUninvoicedArr(3,i) = rs1(groupRateType)
					    	invUninvoicedArr(4,i) = lblTypes(3,j)
						rs1.MoveNext
						Wend
					    rs1.Close
					end if
				Next

			Next 'i
		end if

	'	get price of each Assessment type based on billing rate and add to lblTypes array
	    For i = 0 To lblTypesRows
	    	if lblTypes(3,i) then
				SQL = "SELECT items." & groupRateType & ", items.itemID FROM products.items WHERE items.itemID=" & lblTypes(3,i)
				rs1.Open SQL, productsConn, 0,1
			    While Not (rs1.EOF Or rs1.BOF)
			    	lblTypes(4,i) = rs1(groupRateType)
				rs1.MoveNext
				Wend
			    rs1.Close
			end if
		Next


	    'response.write("<h4>Rates (unadjusted)</h4>")
	'	calculate price subtotals for each assessment type
		preAdjTotal = 0
	    For i = 0 To lblTypesRows
	    	lblTypes(5,i) = lblTypes(2,i) * lblTypes(4,i)
	    	preAdjTotal = preAdjTotal + lblTypes(5,i)
	    Next 'i


	    For i = 0 To lblTypesRows
			if ( lblTypes(2,i) <> 0  AND lblTypes(2,i) <> "0" AND whichLbl = lblTypes(0,i) AND orderID = 0) then
				Select Case varToReturn
				  Case "itemID"
				    getUnbilledVar = lblTypes(3,i)

				  Case "itemName"
				    getUnbilledVar = lblTypes(9,i)

				  Case "itemNum"
				    getUnbilledVar = lblTypes(1,i)

				  Case "itemQ"
				    getUnbilledVar = lblTypes(2,i)
				End Select

			end if

			if orderID = 0 then getUnbilled = getUnbilledVar

	    Next 'i
	
	    if orderID <> 0 then
	    	For i = 0 To UBound(invUninvoicedArr,2)
				invID = invUninvoicedArr(0,i)
				invCost = invUninvoicedArr(3,i)
				response.write("<br />invCost: " & invCost & "<br />")
				lblversion = invUninvoicedArr(1,i)
				itemID = invUninvoicedArr(4,i)
				call addToOrderAssessments(orderID,invID,invCost,lblversion,itemID)
	    	Next
		end if
		'getUnbilled = 1
		response.write("<br />unbilled assessments FOUND<br />")		
	else
		response.write("<br />NO unbilled assessments<br />")
		getUnbilled = 1
	end if
end if


end function






















function addToOrderAssessments(orderID,invID,invCost,lblversion,itemID)

	rsDB.cursorLocation = 3
	rsDB.Open "records.orderassessments",recordsConn ,1,3 ' to orderHistory table
	rsDB.Addnew
	rsDB("orderID") = orderID ' account holder ID
	rsDB("invID") = invID ' account holder ID
	rsDB("invCost") = invCost ' account holder ID
	rsDB("lblversion") = Trim(lblversion) ' account holder ID
	rsDB("itemID") = Trim(itemID) ' account holder ID
	rsDB.update
	rsDB.close
	response.write("<br />addToOrderAssessments: orderID= " & orderID & ", invID=" & invID & "<br />")

end function

%>

<%
function sendOrderViaEmail(orderID,singleEmail,invoiceHtml)


'	+++++	Define page vars
	tableWidth = 640
	invoiceTableWidth =  640
	invoiceColSpan =  2
	colspan = 4
'	account.ID always must be passed in from the parent page

'	shipMethodID passed in from parent page or set by this page
'	poNum passed in from parent page or set by this page
'	comments passed in from parent page or set by this page

'	pageType set or default will be 'order'
	if pageType <> "Invoice" then pageType = "Order"

'	+++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	cart_invoice code
	
	barColor = "#CBE1FC"
	textInBarColor = "#000000"'"#666666"
	
	hrHtml = "<tr><td colspan='" & invoiceColSpan & "' height='2' bgcolor='#999999'></td></tr>"
	openTable = "<div align='center'><center><table class='fontMedPO' border='0' cellpadding='0' cellspacing='0' width='" & invoiceTableWidth & "'>"
'	openTable = "<div align='center'><center><table class='fontMedPO' border='0' cellpadding='0' cellspacing='0' width='100%'>"
	closeTable = "</table></center></div>"
	
	dim items()' array for itemID, qty, and price and name
'	redim items(application("cartSize"),8)' 0 = itemID, 1 = itemQty, 2 = itemPrice, 3 = itemName, 4=itemWholesaleCost, 5=shipCost,6=itemWeight, 7=itemNum, 8=itemPriceText
	redim items(application("cartSize"),8)' 0 = itemID, 1 = itemQty, 2 = itemPrice, 3 = itemName, 4=itemWholesaleCost, 5=shipCost,6=itemWeight, 7=itemNum, 8=itemPriceText
	Set rsDB = Server.CreateObject("ADODB.Recordset")
	
	allDigitalOrder = 1
	payMethodID = 0
	datePaid = null
	appCode = null
	checkNum = null
	shipDate = null
	shipNum = null
	shipMethod = null
	colorCode = null
	
	if orderID > 0 then ' Set vars from database
		pageTitle = pageTitle & " #" & orderID
		SQL = "SELECT orders.*, shipping.shipMethod, shipping.colorCode, terms.terms FROM (records.orders LEFT JOIN records.shipping ON orders.shipMethodID = shipping.shipMethodID) LEFT JOIN records.terms ON orders.termsID=terms.termsID WHERE orderID = " & orderID
	'	Response.Write("<br>SQL=" & SQL)
		rsDB.open SQL, recordsConn,0,1
		if not rsDB.BOF and not rsDB.EOF then ' record found
			dateAdded = FormatDateTime( rsDB("dateAdded"), 2) ' date order added
			invoiceID = rsDB("ID")
			groupCode = rsDB("groupCode") ' asi specific
			allDigitalOrder = rsDB("allDigitalOrder")

			orderTypeID = cInt(rsDB("orderTypeID"))
			response.write("<br />orderTypeID:" & orderTypeID & "<br />")
		'	proForm = false
		'	if orderTypeID = 4 or orderTypeID = 6 or orderTypeID = 8 then proForm = true
			
			poNum = rsDB("poNum")		
	'		comments = rsDB("comments")
	
			datePaid = rsDB("datePaid")
			payMethodID = rsDB("payMethodID")
			terms = rsDB("terms")
			
			appCode = rsDB("appCode")
			checkNum = rsDB("checkNum")
			
			shipDate = rsDB("shipDate")
			shipNum = rsDB("shipNum")
			shipMethodID = rsDB("shipMethodID")
			shipMethod = rsDB("shipMethod") ' shipping table
			colorCode = rsDB("colorCode") ' shipping table
			
			adjAmount = rsDB("adjAmount")
			if isNull(adjAmount) then adjAmount = 0
			adjText = rsDB("adjText")

			originalShipCostTotal = rsDB("shipCostTotal")
			if not isNumeric(originalShipCostTotal) or originalShipCostTotal = "" then originalShipCostTotal = 0 ' set to zero so the system uses this saved value even if it is zero
			
			originalSalesTax = rsDB("salesTax")
			if not isNumeric(originalSalesTax) or originalSalesTax = ""  then originalSalesTax = 0
			
			discountPercent = rsDB("discountPercent")
			discountName = rsDB("discountName")
							
			rsDB.close
			
'			comments stored in their own table
			comments = getComments(orderID) ' ssi/functions_extras
			
'			Clear cart session vars
			for c = 1 to application("cartSize")
				session("itemID" & c ) = ""
				session("itemNum" & c ) = ""
				session("itemName" & c ) = ""
				session("itemQ" & c ) = 0
				session("itemPrice" & c ) = 0
			next
			
'			Set cart session vars with info from database
			SQL = "SELECT orderDetails.* FROM records.orderDetails WHERE orderID = " & orderID & " ORDER BY itemID"
			cartItem = 0
			rsDB.open SQL, recordsConn,0,1
			if not rsDB.BOF and not rsDB.EOF then' record found
				do while not rsDB.EOF
					cartItem = cartItem + 1
'					put items in cart
					items(cartItem,0) = rsDB("itemID")
					items(cartItem,1) = rsDB("itemQuantity")
					items(cartItem,2) = cInt(rsDB("itemPrice"))
					
					items(cartItem,3) = rsDB("itemName")
					items(cartItem,4) = rsDB("itemWholesaleCost")
					items(cartItem,5) = rsDB("shipCost")
					items(cartItem,6) = 0
					items(cartItem,7) = getItemNum(rsDB("itemID"))
					items(cartItem,8) = currencyTest(items(cartItem,2))

'					load cart sessions for use by getInvoiceTotals()
					session("itemID" & cartItem ) = items(cartItem,0)
					session("itemNum" & cartItem ) = items(cartItem,7)
					session("itemName" & cartItem ) = items(cartItem,3)
					session("itemQ" & cartItem ) = items(cartItem,1)
					session("itemPrice" & cartItem ) = items(cartItem,2)
				
					if items(cartItem,1) = "0" then exit do
					rsDB.movenext
				loop
			end if
			rsDB.close
			
		end if ' not rsDB.BOF and not rsDB.EOF	
	end if

	if invoiceID > 0 then ' get acount info
'		SQL = "SELECT account.*, accountInfo.* FROM account INNER JOIN accountInfo ON account.ID = accountInfo.ID WHERE account.ID = " & invoiceID
		SQL = "SELECT account.*, accountInfo.* FROM (records.account LEFT JOIN records.accountInfo ON account.ID=accountInfo.ID) WHERE account.ID=" & invoiceID
'		Response.Write("<br>SQL=" & SQL)
		rsDB.open SQL, recordsConn,1,3
		if not rsDB.BOF and not rsDB.EOF then ' record found	
'		+++++	Begin account variable retreival: 9/21/5
'			dateAdded = rsDB("dateAdded") ' date account added - will overRide orderDate
			activeRecord = CBool(rsDB("activeRecord"))
						
			accountType = rsDB("accountType")
					
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			email = rsDB("email")
			password = rsDB("password")
			acceptOffers = rsDB("acceptOffers")
	'		acceptNotices = rsDB("acceptNotices") ' automated emails
			howLearnedAbout = rsDB("howLearnedAbout")
					
			phoneNum = rsDB("phoneNum")
	'		phoneNumCell = rsDB("phoneNumCell")
			faxNum = rsDB("faxNum")
				
			billAdd = rsDB("billAdd")
			billAdd2 = rsDB("billAdd2")
			billCity = rsDB("billCity")
			billState = rsDB("billState")
			billZip = rsDB("billZip")
			billCountry = rsDB("billCountry") ' country code
					
			sameShip = rsDB("sameShip")
			companyName = rsDB("companyName")
			shipName = rsDB("shipName")
					
			shipAdd = rsDB("shipAdd")
			shipAdd2 = rsDB("shipAdd2")
			shipCity = rsDB("shipCity")
			shipState = rsDB("shipState")
			shipZip = rsDB("shipZip")
			shipCountry = rsDB("shipCountry") ' country code

'			proOrg = rsDB("proOrg") ' PS specific
'			proID = rsDB("proID") ' PS specific
'			dirName = rsDB("dirName") ' PS specific
'			dirPhone = rsDB("dirPhone") ' PS specific
'			dirEmail = rsDB("dirEmail") ' PS specific
			
'			+++++	End account variable retreival
		end if
		rsDB.Close
	end if ' invoiceID > 0

'	format and create invoice html

'	Billing and shipping address info
	invoiceColSpan = 2
	if billCountry <> "840" then billCountryName = "<br>&nbsp;&nbsp;" & getCountryName(billCountry)
	billTo = "<tr class='fontMedPO'><td align='left' valign='top' colspan='2'><img src='" & getServerImageUrl() & application("cartFolder") & "/images/cart/cart_billto.gif' width='90' height='25' alt='Bill to:'><br>&nbsp;&nbsp;" & firstName & "&nbsp;" & lastName & "<br>&nbsp;&nbsp;" & billAdd
	if not isNull(billAdd2) then billTo = billTo & "<br>&nbsp;&nbsp;" & billAdd2
	billTo = billTo & "<br>&nbsp;&nbsp;" & billCity & ",&nbsp;" & billState & "&nbsp;&nbsp;" & billZip & billCountryName
	billTo = billTo & "<br>&nbsp;&nbsp;" & phoneNum
	billTo = billTo & "<br>&nbsp;&nbsp;<a href='mailto:" & email & "' class='linkMed'>" & email & "</a></td>"

	if shipCountry <> "840" then shipCountryName = "<br>&nbsp;&nbsp;" & getCountryName(shipCountry)
	shipTo = "<td align='left' valign='top'><img src='" & getServerImageUrl() & application("cartFolder") & "/images/cart/cart_shipto.gif' width='90' height='25' alt='Ship to:'>"
	if not isNull(companyName) then shipTo = shipTo & "<br>&nbsp;&nbsp;" & companyName
	if not isNull(shipName) then shipTo = shipTo & "<br>&nbsp;&nbsp;" & shipName
	if not isNull(shipAdd) then shipTo = shipTo & "<br>&nbsp;&nbsp;" & shipAdd
	if not isNull(shipAdd2) then shipTo = shipTo & "<br>&nbsp;&nbsp;" & shipAdd2
	shipTo = shipTo & "<br>&nbsp;&nbsp;" & shipCity & ",&nbsp;" & shipState & "&nbsp;&nbsp;" & shipZip & shipCountryName
	if not isNull(poNum) then shipTo = shipTo & "<br>&nbsp;&nbsp;<b>PO#: " & poNum & "</b>"
	shipTo = shipTo & "</td></tr>"

'	Invoice pricing rate info note line
	if not isNumeric(orderTypeID) or orderTypeID = "" or isNull(orderTypeID) then orderTypeID = 7 ' error
	'orderTypeText = "This is a " & orderTypes(0,orderTypeID) & " priced order"
	orderTypeText = "This invoice is calculated for group " & groupCode & " at the " & orderTypes(0,orderTypeID) & " rate"

'	asi specific
 	if not isNull(groupCode) and isNumeric(groupCode) and groupCode <> "" then orderTypeText = orderTypeText & " for group " & groupCode & ".<br><strong><em>(All invoice payments are due within 30 days, after which a 15% late fee will be applied.)</em></strong>"
'	asi specific
 	if allDigitalOrder then orderTypeText = orderTypeText & "<br>All items in this order are digital media. No shipping is required."
	
	'theRateHtml = "<tr class='fontMedPO'><td colspan='" & invoiceColSpan & "' align='center' colspan='2'>&nbsp;<br>" & orderTypeText & "<br>&nbsp;</td></tr>" ' functions_accounts
	theRateHtml = "<tr class='fontMedPO'><td align='center' colspan='3'>&nbsp;<br>" & orderTypeText & "<br>&nbsp;</td></tr>" ' functions_accounts
	
'	block1 = openTable & "<tr><td width='" & invoiceTableWidth/2 & "'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='" & invoiceTableWidth/2 & "' height='2'></td><td width='" & invoiceTableWidth/2 & "'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='" & invoiceTableWidth/2 & "' height='2'></td></tr>"
	''block1 = openTable &	"  <tr><td width='50%'></td>"
	block1 = openTable 
	'block1 = block1 &		"    <td width='50%'></td></tr>"
	'block1 = block1 & billTo & shipTo  & theRateHtml & closeTable
	block1 = block1 & billTo & shipTo & theRateHtml & closeTable

	invoiceColSpan = 3
	
'	Order # and date
	orderNumLink = "&nbsp;"
	if isNumeric(orderID) and orderID > 0 then orderNumLink = "<b>Order #" & orderID & "</b>"

'	Terms
	termsText = ""
	if terms <> "" and not isNull(terms) then termsText = "Terms: " & terms
	
'	block2Html = "<tr><td width='" & (invoiceTableWidth-160)/2 & "'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='" & (invoiceTableWidth-160)/2 & "' height='1'></td><td width='160'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='160' height='1'></td><td width='" & (invoiceTableWidth-160)/2 & "'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='" & (invoiceTableWidth-160)/2 & "' height='1'></td></tr>"
	'block2Html = "<tr><td width='35%'></td><td width='30%'></td><td width='35%'></td></tr>"
	block2Html = block2Html & "<tr class='fontMedPO'><td><font color='" & textInBarColor & "'>" & orderNumLink & "</font></td>"
	block2Html = block2Html & "	<td align='center'><font color='" & textInBarColor & "'><b>" & termsText & "</b></font></td>"
	block2Html = block2Html & "	<td align='right'><font color='" & textInBarColor & "'><b>" & pageType & " date " & dateAdded & "</b></font></td></tr>"
	block2Html = block2Html & "<tr><td style='background-color: #CBE1FC; border: #666666; border-style: solid; border-width: 1px;' colspan='" & invoiceColSpan & "'>&nbsp;</td></tr>"
	block2Html = block2Html & "<tr><td colspan='" & invoiceColSpan & "'>&nbsp;</td></tr>"
	block2 = openTable & block2Html & closeTable
	
'	items list table
	invoiceColSpan = 5
	hrHtml = "<tr><td colspan='" & invoiceColSpan & "'><br></td></tr>"
	itemsHeader =				"<table class='fontMedPO' border='0' cellpadding='0' cellspacing='0' width='" & invoiceTableWidth & "''><tr>"
	itemsHeader = itemsHeader & "<td></td>"
	itemsHeader = itemsHeader & "<td></td>"
	itemsHeader = itemsHeader & "<td></td>"
	itemsHeader = itemsHeader & "<td></td>"
	itemsHeader = itemsHeader & "<td></td>"
	itemsHeader = itemsHeader & "</tr>"
'	itemsHeader = "<tr><td width='40'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='40' height='1'></td><td width='100'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='100' height='1'></td><td width='" & invoiceTableWidth-300 & "'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='" & invoiceTableWidth-300 & "' height='1'></td><td width='80'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='80' height='1'></td><td width='80'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='80' height='1'></td></tr>"
    itemsHeader = itemsHeader & "<tr><td align='center' valign='bottom'><b>QTY</td>"
	itemsHeader = itemsHeader & "<td align='left' valign='bottom'><b>SKU</td>" ' Item #
	itemsHeader = itemsHeader & "<td align='left' valign='bottom'><b>DESCRIPTION</td>" ' Item name
    itemsHeader = itemsHeader & "<td align='right' valign='bottom'><b>UNIT&nbsp;PRICE</td>"
    itemsHeader = itemsHeader & "<td align='right' valign='bottom'><b>TOTAL&nbsp;</td></tr>"
	itemsHeader = itemsHeader & hrHtml
	
	bgColor = "#ffffff"
	
'	list items from shopping cart
	for counter = 1 to cartItem
'		items(c,x): 0 = itemID, 1 = itemQty, 2 = itemPrice, 3 = itemName, 4=itemWholesaleCost, 5=shipCost, 6=itemWeight	, 7=itemNum, 8=htmlPrice
		if items(counter,0) > 0 then
			itemsInfo = itemsInfo & "<tr><td bgcolor='" & bgColor & "' align='center' height='22'>" & items(counter,1) & "</td>"
			itemsInfo = itemsInfo & "<td bgcolor='" & bgColor & "'>" & items(counter,7) & "</td>"
			itemsInfo = itemsInfo & "<td bgcolor='" & bgColor & "'>" & items(counter,3) & "</td>"
			itemsInfo = itemsInfo & "<td bgcolor='" & bgColor & "' align='right'>" & items(counter,8) & "</td>"
			itemsInfo = itemsInfo & "<td bgcolor='" & bgColor & "' align='right'>" & currencyTest((CDbl(items(counter,2)) * CInt(items(counter,1)))) & "</td></tr>"

			if bgColor = "#ffffff" then
				bgColor = "#eeeeee"
				else
					bgColor = "#ffffff"
			end if
		end if
	next
	
	itemsInfo = itemsInfo & hrHtml
	block3 = openTable & itemsHeader & itemsInfo

	itemCount = 0
	orderCount = 0' to verify order

'	+++++	Get invoice totals	
'	These vars will be generated by getInvoiceTotals()
	invoiceTotal = 0
	subTotal = 0
	itemsWholesaleTotal = 0
	shipCostTotal = 0
	salesTax = 0
	shipWeight = 0
	salesTaxHtml = ""
	invoiceTotalNoShipping = getInvoiceTotalsV2(orderID,orderTypeID) '  ssi/functions_accounts
	subTotal = session("subTotal")
	
'	+++++	Get shipping costs and info
'	These vars will be generated by getShippingInfo()
	shippingText = ""
	shippingInfoHtml = ""
	shipMethod = ""	
	shipCostTotal = 0
	call getShippingInfo(shipCountry,shipMethodID) ' shipCountry=country code '  ssi/functions_accounts

'	Use calculated ship cost or ship cost saved with the order?
'	if the shipCostTotal is already saved with an order then use that value
	if not isNull(originalShipCostTotal) then shipCostTotal = originalShipCostTotal

'	Generate totals for invoice
	invoiceTotal = invoiceTotalNoShipping + shipCostTotal
	taxableTotal = subTotal ' merchandise total
	

'	+++++	Generate html for invoice totals display
'	generate merchandise total and discount html if needed
	discountPercentHtml = ""
	if discountPercent <> 0 then
'		update taxableTotal
		taxableTotal = subTotal - round((subTotal * discountPercent),2)
		discountPercentHtml = "<tr><td colspan='4' align='right'> Merchandise total:&nbsp;</td><td align='right'>" & currencyTest(subTotal) & "</font></td></tr>"
		discountPercentHtml = discountPercentHtml & "<tr><td colspan='4' align='right'>" & discountName & " discount:&nbsp;</td><td align='right'>-" & currencyTest(round(subTotal * discountPercent,2)) & "</font></td></tr>"
		discountPercentHtml = discountPercentHtml & hrHtml
	end if
	
'	generate taxable total line html : taxableTotal = subTotal - (subTotal * discountPercent)
	taxableTotalHtml = "<tr><td colspan='4' align='right'>Subtotal:&nbsp;</td><td align='right'>" & currencyTest(taxableTotal) & "</td></tr>"
'	taxableTotalHtml = "<tr><td colspan='4' align='right'>Taxable total:&nbsp;</font></td><td align='right'>" & currencyTest(taxableTotal) & "</font></td></tr>"

'	generate salesTax html if needed	
	if salesTax > 0 then
		salesTaxHtml = "<tr><td colspan='4' align='right'>" & salesTaxHtml & "</td><td align='right'>" & currencyTest(salesTax) & "</td></tr>"
		else
			salesTaxHtml = ""' the text is set in the getInvoiceTotals() function ssi/functions_accounts
	end if

	shippingInfoHtml = "<tr><td colspan='4' align='right'>Ship Digital Medium:</td><td align='right'>" & currencyTest(shipCostTotal) & "</td></tr>"

'	orderSubTotal = invoice total before any order adjustments (adjAmount)
	orderSubTotal = taxableTotal + salesTax + shipCostTotal
	
	orderTotalHtml = hrHtml & "<tr class='fontMedPO'><td colspan='4' align='right'><b>Total Due:</b>&nbsp;</td><td align='right'><b>" & currencyTest(invoiceTotal) & "</b></td></tr>"
'	orderTotalHtml = hrHtml & "<tr class='fontMedPO'><td colspan='4' align='right'><b>" & pageType & " total:</b>&nbsp;</font></td><td align='right'><b>" & currencyTest(invoiceTotal) & "</b></font></td></tr>"

'	generate footer with company address info
	footer = openTable & "<tr><td align='center'>"
	footer = footer & "<small>" & Application("companyName") & " | " & Application("companyAddress") & " | " & Application("cityStateZip") & "<br>" & Application("phoneNum") & " | "
	if application("phoneNumTollFree") <> "" then footer = footer & "Toll free: " & application("phoneNumTollFree") & " | "
	'if application("faxNum") <> "" then footer = footer & "Fax: " & application("faxNum") & "<br>"
	footer = footer & "<a href='mailto:" & Application("mainEmail") & "?subject=" & Application("domainName") & ":' class='linkMed'>" & Application("mainEmail") & "</a> | "
	footer = footer & "<a href='http://www." & Application("vanityDomainName") & "' class='linkMed' target='_blank'>www." & Application("vanityDomainName") & "</a><br>"
	footer = footer & "</td></tr>" & closeTable

'	assemble html ' 2/11/7
	block4 = discountPercentHtml & taxableTotalHtml & salesTaxHtml & shippingInfoHtml & adjAmountInfoHtml & orderTotalHtml

'	Add attached Assessments if available
	SQL = "SELECT orderassessments.* FROM records.orderassessments WHERE orderID=" & orderID & " ORDER BY ID ASC"
	Set rsDB = Server.CreateObject("ADODB.Recordset")
	rsDB.Open SQL, recordsConn,1,1
	if not rsDB.BOF and not rsDB.EOF then
		block4 = block4 & "<tr><td colspan='5'>&nbsp;<br><b>Assessments included on this invoice:</b>"
		while not rsDB.eof
			block4a = block4a & ( rsDB("invID") & " (" & rsDB("lblversion") & "), ")
			rsDB.MoveNext
		wend
		block4a = LEFT(block4a, (LEN(block4a)-2)) 'remove last comma and space
		block4 = block4 & block4a & "</td></tr>"
	end if

'	Add comments if available
	if not isNull(comments) then block4 = block4 & "<tr><td colspan='5'>&nbsp;<br><b>Comments:</b>&nbsp;" & comments & "</b></td></tr>"

'	Add date paid info if available
	if isDate(datePaid) then
		block4 = block4 & "<tr><td colspan='5'>&nbsp;<br>This " & lcase(pageType) & " has been <font color='#009900'>paid in full</font> by " & getPaymentText(payMethodID) & " on " & datePaid & "." ' functions_formatting
		if not isNull(appCode) then block4 = block4 & "<br>Approval code: " & appCode & "&nbsp;"
		if not isNull(checkNum) then block4 = block4 & "<br>Check number: " & checkNum
		block4 = block4 & "</td></tr>"
	end if
	
'	Add shipping info if available
	if isDate(shipDate) then
		block4 = block4 & "<tr><td colspan='5'>&nbsp;<br>This order <font color='#009900'>shipped</font> on " & shipDate & " by <font color='#" & colorCode & "'>" & shipMethod & "."
		if not isNull(shipNum) then block4 = block4 & "<br>Tracking #" & getShipNumLink(shipMethod,shipNum,"") ' functions_formatting
		block4 = block4 & "</td></tr>"
	end if

	block4 = block4 & closeTable
	
	block5 = openTable & "<tr><td>&nbsp;</td></tr>"
	block5 = block5 & "<tr><td style='background-color: #CBE1FC; border: #666666; border-style: solid; border-width: 1px;'>&nbsp;</td></tr>"
	block5 = block5 & closeTable
	
	invoiceHtml = block1 & block2 & block3 & block4 & block5 & footer
	'invoiceHtml = block1 & block2 & block3 & block4 & block5 & footer
'	Response.Write(invoiceHtml)
	set rsDB = Nothing






	block1Data = invoiceHtml
	singleEmailSubject = Application("vanityDomainName") & " order #" & orderID
	pageTitle = singleEmailSubject
	
	if not isNull(parseEmail(singleEmail)) then	' valid email address ' ssi/functions_formatting
'			Prepare to email invoice to customer
		block1Title = getBlockHtmlOpenTable(tableWidth+4,"") & getPageTitleBlock(pageTitle,pageIconHtml) & getBlockHtmlCloseTable()' & "&nbsp;"
		block1Heading = ""'<p align='center' class='fontMed'>This order was submitted " & dateAdded & ".<br>" & paymentText & emailShipText & "</p>"
'			block1Heading = getBlockHtmlOpenTable(tableWidth+4,"") & block1Heading & getBlockHtmlCloseTable() & "&nbsp;"
		
'			+++++	Assemble page to email
		htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & block1Title & block1Heading & block1Data & getBlockHtmlFooter()
		'Response.Write ( htmlEmailMessage )
		
'			+++++	Email single email address
		'if sendEmail(singleEmail, application("orderEmail"),singleEmailSubject,htmlEmailMessage,0) then ' ssi/functions_formatting
			'msgCode = 2 ' report emailed
			'msgText = "<img src='../images/system/icon_check.gif'>&nbsp;A copy of order #" & orderID & " has been emailed<br>to " & singleEmail & " <font color='#009900'>successfully</font>.<br>&nbsp;"
			
		'else
			'msgCode = 1 ' mail error
			'msgText = "<img src='../images/system/icon_ex.gif'>&nbsp;A copy of the order could not be emailed<br>to " & singleEmail & ".</font><br>There is a <font color='#990000'>problem with email server</font>.<br>&nbsp;"
		'end if
'jw			response.write("<br><b><font color='red'>singleEmail=" & singleEMail & ", adminEmail=" & session("adminEmail") & "</font></b>")
		
		'email copy to user logged in
		'call sendEmail(session("adminEmail"),singleEmail,singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting

'			+++++	Email copy to admin
		call sendEmail(application("orderEmail"),singleEmail,singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting
''		call sendEmail("tech@connectiveleadership.com",singleEmail,singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting

'			+++++	Email copy to admin
'			call sendEmail(application("adminEmail"),singleEmail,singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting

'			++++++	Update dateEmailed field in orders table
		set rsDB = Server.CreateObject("ADODB.RecordSet")
		rsDB.Open "UPDATE records.orders SET dateEmailed='" & formatDate(date()) & "' WHERE orderID=" & orderID, recordsConn,1,3
		set rsDB = nothing
		
		else ' singleEmail not valid
			msgCode = 3 ' not valid email address
			msgText = "<img src='../images/system/icon_ex.gif'>&nbsp;A copy of the order could not be emailed.<br>The address " & singleEmail & " <font color='#990000'>is not valid</font>.<br>&nbsp;"
	end if
	
end function

%>