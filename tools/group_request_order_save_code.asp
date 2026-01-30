<%


'		++++++++++++++++++++++++++++++++++++++++
'		+++++	Create and save info as an order

'		+++++	Add a new record to the orders DB and save info
		rsDB.CursorLocation = 3
		rsDB.Open "orders", recordsConn ,1 ,3 ' to orders table
		rsDB.Addnew

		rsDB("ID") = ID ' account.ID
		rsDB("timeAdded") = Time()
		rsDB("dateAdded") = date()
		rsDB("dateUpdated") = date()
		
		rsDB("orderTypeID") = orderTypeID
		rsDB("groupCode") = null ' groupCode
		rsDB("allDigitalOrder") = allDigitalOrder
		if allDigitalOrder then rsDB("shipMethodID") = 12 ' digital ' checkNull(shipMethodID,"num")
		if not allDigitalOrder then rsDB("shipMethodID") = 2 ' UPS ground ' checkNull(shipMethodID,"num")
		if allDigitalOrder then rsDB("shipDate") = date() ' nothing to ship
		
		rsDB("poNum") = null ' checkNull(poNum,15)
		
		rsDB("adjAmount") = 0 'checkNull(adjAmount,"num") ' set if a shipping discout applies
		rsDB("adjText") = null 'checkNull(adjText,100) ' set if a shipping discount applies

		rsDB("discountPercent") = 0 'checkNull(discountPercent,"num")' set by checkForDiscount()
		rsDB("discountName") = null 'checkNull(discountName,100)' set by checkForDiscount()

		rsDB("orderMethodID") = 1 ' website
		rsDB("checkNum") = null 'checkNull(Request.Form("checkNum"),15)
		
		rsDB("payMethodID") = 0 ' payMethodID
		
		rsDB.Update
		orderID = rsDB("orderID") ' get new order number (Will be invoice #)
		rsDB.Close
		
	'	comments stored in their own table
		call saveComments(orderID,comments) ' ssi/functions_formatting

'		Create order totals		
		invoiceTotal = 0
		subTotal = 0
		itemsWholesaleTotal = 0
		shipCostTotal = 0
		salesTax = 0
		shipWeight = 0
		
		for counter = 1 to session("cartItem")
			itemName = null ' retreive item names
			shipCost = null
			itemWholesaleCost = null
			itemStock = null
	'		rsDB.Open "SELECT items.proPrice, items.itemNum, items.itemName, items.itemRetailPrice, items.itemWholesaleCost, items.clearanceItem, items.clearancePrice, items.shipCost, items.itemWeight, items.itemStock, items.qtySold FROM items WHERE itemID=" & session("itemID" & counter ), productsConn , 1,3
			rsDB.Open "SELECT items.itemNum, items.itemName, items.itemWholesaleCost, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.clearancePrice, items.clearanceItem, items.shipCost, items.itemWeight, items.itemStock, items.qtySold FROM items WHERE itemID=" & session("itemID" & counter ), productsConn,1,3
			if not rsDB.BOF and not rsDB.EOF then
				itemName = rsDB("itemName")
				
				if rsDB("clearanceItem") then
				'	itemName = rsDB("itemName") & " (clearance)"
					itemName = rsDB("itemName") & " (On sale)"
			'		if session("proForm") and rsDB("proPrice") < rsDB("clearancePrice") then itemName = rsDB("itemName")
				end if
									
				shipCost = rsDB("shipCost")
				itemWeight = rsDB("itemWeight")' grams
				itemWholesaleCost = rsDB("itemWholesaleCost")
				orderTypes(1,0) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
				orderTypes(1,1) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
				orderTypes(1,2) = currencyTest(rsDB("itemPrice2")) ' functions_record_display
				orderTypes(1,3) = currencyTest(rsDB("itemPrice3")) ' functions_record_display
				orderTypes(1,4) = currencyTest(rsDB("itemPrice4")) ' functions_record_display
				orderTypes(1,5) = currencyTest(rsDB("itemPrice5")) ' functions_record_display
				orderTypes(1,6) = orderTypes(1,1)
					
	'			get item price - check if item is on clearance
				itemPrice = 0
				if isNumeric(orderTypes(1,orderTypeID)) then itemPrice = cDbl(orderTypes(1,orderTypeID))
		'		itemPrice = getPrice(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))'  ../ssi/functions_products 
					
	'			remove items from stock
				if application("stockSystem") <> "noTrack" then
					itemStock = rsDB("itemStock") - session("itemQ" & counter )
					rsDB("itemStock") = itemStock
				end if

	'			Increase qtySold tracking count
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

'				Calculate order totals					
				subTotal = subTotal + (itemPrice * session("itemQ" & counter ))
				itemsWholesaleTotal = itemsWholesaleTotal + (itemWholesaleCost * session("itemQ" & counter ))
				shipCostTotal = shipCostTotal +  (shipCost * session("itemQ" & counter ))
				salesTax = salesTax + ((application("salesTax") * (itemPrice * session("itemQ" & counter )))/100)
				shipWeight = shipWeight +  (itemWeight * session("itemQ" & counter ))

'				Update orders table
				SQL = "SELECT orders.* FROM orders WHERE orderID = " & orderID
				rsDB.Open SQL, recordsConn, 1, 3
				if not rsDB.BOF and not rsDB.EOF then	
					rsDB("invoiceTotal") = checkNull(subTotal+shipCostTotal+salesTax,"num")
					rsDB("subTotal") = checkNull(subTotal,"num")
					rsDB("itemsWholesaleTotal") = checkNull(itemsWholesaleTotal,"num")
					rsDB("shipCostTotal") = checkNull(shipCostTotal,"num")
					rsDB("salesTax") = checkNull(salesTax,"num")
					rsDB("shipWeight") = checkNull(shipWeight,"longInt")' grams
					rsDB.update	
				end if
				rsDB.Close
				
				else
					rsDB.close
			end if
		next
		
		session("orderSaved") = true ' set to not allow duplicate orders.  Cart_order_confirm.asp resets


%>