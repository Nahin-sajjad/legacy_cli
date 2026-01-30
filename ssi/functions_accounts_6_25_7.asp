<%
'	ver 7.0 4/12/6
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	<!--#include virtual='/ssi/functions_accounts.asp'-->

'	dim orderTypes()
'	dim prices()

'	Functions:
'	inventoryToCart()
'	getAccountType()
'	getMemberName()
'	getShipState()
'	getShipCountry()
'	getBillCountry()
'	getAccountID()
'	getInvoiceTotals()
'	getShippingInfo()
'	checkForDiscount()
'	getDiscountText()
'	checkForShippingDiscount()
'	getShippingDiscountText()


'	Subs:
'	

'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	++++++	Set up orderType array: Hard code or use groupTypes table
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	++++++	Used in orders_edit.asp, orders_item_lookup.asp, cart_invoice.asp, functions_accounts
'			Will set orderTypeCount if db driven
	dim orderTypes()
	orderTypeCount = 6
'	set rsDBfunction = Server.CreateObject("ADODB.Recordset")
'	rsDBfunction.Open "SELECT groupTypes.groupTypeID, groupTypes.groupType FROM groupTypes WHERE groupTypeID > 0 ORDER BY groupTypeID", recordsConn, 1,1
'	if not rsDBfunction.bof and not rsDBfunction.eof then ' types found
'		orderTypeCount = rsDBfunction.recordCount
		redim orderTypes(1,orderTypeCount+1)

'		while not rsDBfunction.eof		
'			orderTypes(0,rsDBfunction("groupTypeID")) = rsDBfunction("groupType")
'			rsDBfunction.movenext
'		wend
		
		orderTypes(0,1) = "For-Profit (Consultants, etc)"
		orderTypes(0,2) = "Non-Profit"
		orderTypes(0,3) = "Government"
		orderTypes(0,4) = "Claremont Graduate University Student"
		orderTypes(0,5) = "Professional Researcher (Non-consultants)"
		orderTypes(0,6) = "Non-Claremont Graduate University Student"

'		else
'			orderTypeCount = 0
'			redim orderTypes(1,orderTypeCount+1)
	
'	end if
'	rsDBfunction.close
'	set rsDBfunction = nothing	
	orderTypes(0,0) = "Web customer"
	orderTypes(0,orderTypeCount+1) = "Error"
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	++++++	end orderType array code
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
	
	
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	++++++	Set up prices pricing schedule array: Temporary hard code, use db later
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	Used in tools/groups_request_submit.asp and admin/orders_edit.asp
	dim prices(5,6) ' 0,=name, 1=ASI rate, 2=OASI rate, 3=ASSET rate, 4=Double rate, 5=kit cost
	
	prices(0,1) = "For-Profit (consultants)"
	prices(1,1) = 75 ' ASI 1-200 (201-500=$65, >500=$55)
	prices(2,1) = 75 ' OASI 1-200 (201-500=$65, >500=$55)
	prices(3,1) = 50 ' ASSET 1-200 (201-500=$45, >500=$40)
	prices(4,1) = 135 ' ASI & OASI (double) 1-200 (201-500=$117, >500=$99)
	prices(5,1) = 200 ' Starter Kit
	
	prices(0,2) = "Non-Profit Organization"
	prices(1,2) = 35 ' ASI All $35
	prices(2,2) = 35 ' OASI All $35
	prices(3,2) = 0 ' ASSET free
	prices(4,2) = 63 ' ASI & OASI (double) All $63
	prices(5,2) = 175 ' Starter Kit
	
	prices(0,3) = "Government"
	prices(1,3) = 55 ' ASI 1-200 (201-500=$45, >500=$35)
	prices(2,3) = 55 ' OASI 1-200 (201-500=$45, >500=$35)
	prices(3,3) = 40 ' ASSET 1-200 (201-500=$35, >500=$30)
	prices(4,3) = 99 ' ASI & OASI (double) 1-200 (201-500=$81, >500=$63)
	prices(5,3) = 180 ' Starter Kit
	
	prices(0,4) = "Claremont Graduate University Student"
	prices(1,4) = 10 ' ASI 1-200 (201-500=$9, >500=$8)
	prices(2,4) = 10 ' OASI 1-200 (201-500=$9, >500=$8)
	prices(3,4) = 15 ' ASSET 1-200 (201-500=$10, >500=$8.5)
	prices(4,4) = 18 ' ASI & OASI (double) 1-200 (201-500=$17, >500=$16)
	prices(5,4) = 175 ' Starter Kit - Not avaiable
	
	prices(0,5) = "Professional Researcher"
	prices(1,5) = 55 ' ASI 1-200 (201-500=$45, >500=$35)
	prices(2,5) = 55 ' OASI 1-200 (201-500=$45, >500=$35)
	prices(3,5) = 40 ' ASSET 1-200 (201-500=$35, >500=$30)
	prices(4,5) = 99 ' ASI & OASI (double) 1-200 (201-500=$81, >500=$63)
	prices(5,5) = 175 ' Starter Kit
	
	prices(0,6) = "Non-CGU Student"
	prices(1,6) = 20 ' ASI 1-200 (201-500=$45, >500=$35)
	prices(2,6) = 20 ' OASI 1-200 (201-500=$45, >500=$35)
	prices(3,6) = 30 ' ASSET 1-200 (201-500=$35, >500=$30)
	prices(4,6) = 36 ' ASI & OASI (double) 1-200 (201-500=$81, >500=$63)
	prices(5,6) = 175 ' Starter Kit
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	++++++	end prices array code
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++


'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	++++++	Add ASI,OASI,Double,ASSET and starter kit items to cart system: Used in tools/groups_request_submit.asp and admin/orders_edit.asp
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
	function inventoryToCart(subOrderTypeID,subAsiCount,subOasiCount,subDoubleCount,subAssetCount,subStarterKit)
		subAllDigitalOrder = true
		session("cartItem") = 0
		if subAsiCount > 0 then ' asiCount / asiUsers switch
			session("cartItem") = session("cartItem") + 1
			session("itemID" & session("cartItem")) = "1"
			session("itemNum" & session("cartItem")) = "13R"
			session("itemName" & session("cartItem")) = "Individual Instrument (ASI)"
			session("itemQ" & session("cartItem")) = subAsiCount
			session("itemPrice" & session("cartItem")) = prices(1,subOrderTypeID) ' 1=asi
		end if
		
		if subOasiCount > 0 then
			session("cartItem") = session("cartItem") + 1
			session("itemID" & session("cartItem")) = "2"
			session("itemNum" & session("cartItem")) = "13O"
			session("itemName" & session("cartItem")) = "Organizational  Instrument (OASI)"
			session("itemQ" & session("cartItem")) = subOasiCount
			session("itemPrice" & session("cartItem")) = prices(2,subOrderTypeID) ' 2=oasi
		end if
		
		if subDoubleCount > 0 then
			session("cartItem") = session("cartItem") + 1
			session("itemID" & session("cartItem")) = "3"
			session("itemNum" & session("cartItem")) = "13RO"
			session("itemName" & session("cartItem")) = "Double Instrument (ASI & OASI)"
			session("itemQ" & session("cartItem")) = subDoubleCount
			session("itemPrice" & session("cartItem")) = prices(4,subOrderTypeID) ' 4=double
		end if
		
		if subAssetCount > 0 then
			session("cartItem") = session("cartItem") + 1
			session("itemID" & session("cartItem")) = "4"
			session("itemNum" & session("cartItem")) = "13A"
			session("itemName" & session("cartItem")) = "Situational Assesment Technique (ASSET)"
			session("itemQ" & session("cartItem")) = subAssetCount
			session("itemPrice" & session("cartItem")) = prices(3,subOrderTypeID) ' 3=asset
		end if
		
'		if subStarterKit then
'			session("cartItem") = session("cartItem") + 1
'			session("itemID" & session("cartItem")) = "11"
'			session("itemNum" & session("cartItem")) = "ASI-STARTER"
'			session("itemName" & session("cartItem")) = "Starter Kit"
'			session("itemQ" & session("cartItem")) = 1
'			session("itemPrice" & session("cartItem")) = prices(5,subOrderTypeID)
'			subAllDigitalOrder = false ' A physical item in order
'		end if

		inventoryToCart = subAllDigitalOrder
	end function
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	++++++	end populate cart code
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++


	function getAccountType(subID) ' 1/30/6 account.ID
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getAccountType = null
		if subID <> "" and isNumeric(subID) then
			subSQL = "SELECT account.accountType FROM account WHERE ID=" & subID
			rsDBfunction.Open subSQL, recordsConn,1,1 ' Get current customer accountType
			if not rsDBfunction.bof and not rsDBfunction.eof then getAccountType = rsDBfunction("accountType")
			rsDBfunction.close
		end if
		set rsDBfunction = nothing
	end function
	
	function getMemberName(subID) ' 1/30/6 account.ID
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getMemberName = ""
		if subID <> "" and isNumeric(subID) then
			rsDBfunction.Open "SELECT account.firstName, account.lastName FROM account WHERE ID=" & subID, recordsConn, 0,1
			if not rsDBfunction.BOF and not rsDBfunction.EOF then getMemberName = rsDBfunction("firstName") & " " & rsDBfunction("lastName")
			if isNull(getMemberName) then getMemberName = ""
			if getMemberName = " " then getMemberName = ""
			rsDBfunction.Close
		end if
		set rsDBfunction = nothing
	end function
	
	function getShipState(subID) ' 1/30/6 account.ID
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getShipState = ""
		if subID <> "" and isNumeric(subID) then
			SQL = "SELECT accountInfo.shipState, accountInfo.shipCountry FROM accountInfo WHERE ID=" & subID
'			Response.Write("<br>SQL=" & SQL)
			rsDBfunction.Open SQL, recordsConn,0,1
			if not rsDBfunction.BOF and not rsDBfunction.EOF then getShipState = rsDBfunction("shipState")
			rsDBfunction.Close
		end if
		set rsDBfunction = nothing
	end function
	
	function getShipCountry(subID) ' 1/30/6 account.ID
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getShipCountry = 0
		if subID <> "" and isNumeric(subID) then
			SQL = "SELECT accountInfo.shipState, accountInfo.shipCountry FROM accountInfo WHERE ID=" & subID
'			Response.Write("<br>SQL=" & SQL)
			rsDBfunction.Open SQL, recordsConn,0,1
			if not rsDBfunction.BOF and not rsDBfunction.EOF then getShipCountry = rsDBfunction("shipCountry")
			rsDBfunction.Close
		end if
		set rsDBfunction = nothing
	end function
	
	function getBillCountry(subID) ' 1/30/6 account.ID
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getBillCountry = 0
		if subID <> "" and isNumeric(subID) then
			SQL = "SELECT accountInfo.billState, accountInfo.billCountry FROM accountInfo WHERE ID=" & subID
'			Response.Write("<br>SQL=" & SQL)
			rsDBfunction.Open SQL, recordsConn,0,1
			if not rsDBfunction.BOF and not rsDBfunction.EOF then getBillCountry = rsDBfunction("billCountry")
			rsDBfunction.Close
		end if
		set rsDBfunction = nothing
	end function
	
	function getAccountID(subOrderID) ' 1/30/6 get account.ID from orders.orderID
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getAccountID = null
		if subOrderID <> "" and isNumeric(subOrderID) then
			SQL = "SELECT orders.ID FROM orders WHERE orders.orderID=" & subOrderID
'			Response.Write("<br>SQL=" & SQL)
			rsDBfunction.Open SQL, recordsConn,0,1
			if not rsDBfunction.BOF and not rsDBfunction.EOF then getAccountID = rsDBfunction("ID")
			rsDBfunction.Close
		end if
		set rsDBfunction = nothing
	end function

	function getInvoiceTotals(orderID)
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
'		global session() cart vars must be set
'		global discountPercent must be set
'		global adjAmount must be set
'		global originalSalesTax must be set

'		Vars generated by getInvoiceTotals() routine
		subTotal = 0
		itemsWholesaleTotal = 0
		shipCostTotal = 0
		shipWeight = 0
		salesTax = 0
		
		salesTaxHtml = ""
	
		if orderID = "" then orderID = 0
	
		for c = 1 to application("cartSize") ' get wholesale cost and ship info from DB
			if isNumeric(session("itemID" & c )) and session("itemID" & c ) <> "" then
				SQL = "SELECT items.itemWholesaleCost, items.shipCost, items.itemWeight FROM items WHERE itemID=" & session("itemID" & c )
				
				rsDBfunction.open SQL, productsConn,0,1
				if not rsDBfunction.bof and not rsDBfunction.eof then ' item found
					if isNumeric(session("itemQ" & c )) then session("itemQ" & c ) = cDbl(session("itemQ" & c )) else session("itemQ" & c ) = 0
					itemsWholesaleTotal = itemsWholesaleTotal + (rsDBfunction("itemWholesaleCost") * session("itemQ" & c ))
				'	orderTypes(1,0) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
				'	orderTypes(1,1) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
				'	orderTypes(1,2) = currencyTest(rsDB("itemPrice2")) ' functions_record_display
				'	orderTypes(1,3) = currencyTest(rsDB("itemPrice3")) ' functions_record_display
				'	orderTypes(1,4) = currencyTest(rsDB("itemPrice4")) ' functions_record_display
				'	orderTypes(1,5) = currencyTest(rsDB("itemPrice5")) ' functions_record_display
				'	orderTypes(1,6) = orderTypes(1,1)
				'	itemPrice = 0
				'	if isNumeric(orderTypes(1,orderType)) then itemPrice = cDbl(orderTypes(1,orderType))
					
					if isNumeric(session("itemPrice" & c )) then session("itemPrice" & c ) = cDbl(session("itemPrice" & c )) else session("itemPrice" & c ) = 0
					subTotal = subTotal + (session("itemPrice" & c ) * session("itemQ" & c ))
					
						
					shipCostTotal = shipCostTotal + (rsDBfunction("shipCost") * session("itemQ" & c ))' application("shippingSystem") = "flatFee" system uses this
					shipWeight = shipWeight + (rsDBfunction("itemWeight") * session("itemQ" & c ))' grams
					itemCount = itemCount + session("itemQ" & c )
					orderCount = orderCount + 1
				end if
				rsDBfunction.close
			end if
		next

		subTotal = round(subTotal,2)
		set rsDBfunction = nothing
		
'		generate adjustment text and amount:
		if not isNumeric(adjAmount) or adjAmount = "" then adjAmount = 0
	
'		taxableTotal - Tax product total after discount
		taxableTotal = subTotal - round((subTotal * discountPercent),2) ' (items*quantity) - discount
		
'		generate sales tax
		if orderID = 0 or originalSalesTax = "recalculate" then ' Create new sales tax amount
			if lCase(left(shipState,2)) = lcase(application("salesTaxStateShort")) or lCase(shipState) = lcase(application("salesTaxState")) then ' set in global.asa
				salesTax = round(taxableTotal * (application("salesTax")*.01),2)' 9/16/4
				salesTaxHtml = application("salesTax") & "% " & application("salesTaxState") & " sales tax:&nbsp;"
				else
					salesTax = 0
					salesTaxHtml = ""
			end if
			else ' Existing order : salesTax loaded from the db - already calculated 
				salesTax = originalSalesTax
				if isNull(originalSalesTax) then salesTax = 0 ' error - should be set
				salesTaxHtml = "Sales tax:&nbsp;"
		end if
		
'		shipping weight = 0 or actual grams if application("shippingSystem") = "flatFee"
		if isNumeric(shipWeight) then
			shipWeight = round(shipWeight,0)
			if shipWeight < 1 then shipWeight = 1 ' use at least 1 gram
			else ' there has been an error
				Response.Redirect("http://www." & application("domainName") & "/" & application("cartFolder") & "/cart_error.asp?eCode=3&data=" & shipWeight)
		end if

		getInvoiceTotals = taxableTotal + salesTax + adjAmount
	end function
	
	sub getShippingInfo(shipCountry,shipMethodID)'	generate shipping info
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		if isNull(shipMethodID) or shipMethodID = 0 or shipMethodID = "" then shipMethodID = 2 ' default to UPS ground
		
'		Vars generated by getShippingInfo() routine
		shippingInfoHtml = ""
		shippingText = ""
		if isNull(shipCostTotal) or shipCostTotal = "" then shipCostTotal = 0
'		shipCostTotal must be set if using the 'flatFee' shipping system
		
		rsDBfunction.Open "SELECT shipping.shipMethod, shipping.colorCode, shipping.shippingBaseRate, shipping.shippingEachItem, shipping.shippingBaseRateOverseas, shipping.shippingEachItemOverseas, shipping.shippingBaseRateCanada, shipping.shippingEachItemCanada, shipping.shipWeightMultiplier FROM shipping WHERE shipMethodID=" & shipMethodID, recordsConn,0,1
		if rsDBfunction.bof and rsDBfunction.EOF then ' no record found
			rsDBfunction.Close
			set rsDBfunction = nothing
		'	Response.Redirect("http://www." & application("domainName") & "/" & application("cartFolder") & "/cart_error.asp?eCode=1&data=" & shipMethodID)
			Response.Redirect("../" & application("cartFolder") & "/cart_error.asp?eCode=1&data=" & shipMethodID)
			else '	find shipping costs
				shipWeightMultiplier = rsDBfunction("shipWeightMultiplier")
				shipMethod = rsDBfunction("shipMethod")
				if not isNull(rsDBfunction("colorCode")) then shipMethod = "<font color='#" & rsDBfunction("colorCode") & "'>" & shipMethod & "</font>"
			
				select case shipCountry
					case 840' USA
						shippingBaseRate = rsDBfunction("shippingBaseRate")
						shippingEachItem = rsDBfunction("shippingEachItem")
					case 124' Canada
						shippingBaseRate = rsDBfunction("shippingBaseRateCanada")
						shippingEachItem = rsDBfunction("shippingEachItemCanada")
						shipExtraText = " to Canada"
					case else' other international
						shippingBaseRate = rsDBfunction("shippingBaseRateOverseas")
						shippingEachItem = rsDBfunction("shippingEachItemOverseas")
						shipExtraText = " internationally"
				end select
		end if
		rsDBfunction.Close
	
		if application("shippingSystem") = "flatFee" then
			shippingText = "Ship " & shipMethod & shipExtraText
			shippingInfoHtml = shippingText & ":&nbsp;"
			if shipCountry <> 840 then shipCostTotal = shipCostTotal + shippingBaseRate' add base rate for non-domestic flat fee orders
					
			else
				if application("shippingSystem") = "weight" then
					shipWeight = round(shipWeight,0) ' grams
					shipWeightLbs = round(shipWeight / 448,0)
					if shipWeightLbs < 1 then shipWeightLbs = 1
					
					shipCostTotal = round(shippingBaseRate + (shipWeightMultiplier * shipWeightLbs ),2)
					
					shippingText = "Ship " & shipWeightLbs & "&nbsp;lbs. " & shipMethod & shipExtraText
					shippingInfoHtml = shippingText & ":&nbsp;"
					else
						if application("shippingSystem") = "perItem" then
							shipCostTotal = round(shippingBaseRate + (itemCount*shippingEachItem),2)
							shippingText = "Ship " & itemCount & " items " & shipMethod & shipExtraText
							shippingInfoHtml = shippingText & ": " & currencyTest(shippingBaseRate) & " + (" & itemCount & " x " & currencyTest(shippingEachItem) & ")=&nbsp;"
							else' error
								Response.Redirect("http://www." & application("domainName") & "/" & application("cartFolder") & "/cart_error.asp?eCode=2&data=" & application("shippingSystem"))
						end if
				end if
		end if
		set rsDBfunction = nothing
	end sub
	
	sub checkForDiscount() ' site-wide sale
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		SQL = "SELECT discounts.discountPercent, discounts.displayDiscount, discounts.discountName, discounts.colorCode, discounts.discountDesc FROM discounts WHERE activeRecord=true AND discountType=1 AND (startDate <= #" & date() & "# AND endDate >= #" & date() & "#)"
		rsDBfunction.open SQL, recordsConn, 0, 1
		if not rsDBfunction.bof and not rsDBfunction.eof then ' there is a sale in progress
			displayDiscount = rsDBfunction("displayDiscount")
			discountPercent = rsDBfunction("discountPercent")
			discountName = rsDBfunction("discountName")
			colorCode = rsDBfunction("colorCode")
			discountDesc = rsDBfunction("discountDesc")
	'		Response.Write("<br>discountPercent2=" & discountPercent )
		end if
		rsDBfunction.close
		set rsDBfunction = nothing
	end sub
	
	function getDiscountText() ' site-wide sale
		getDiscountText = ""
		call checkForDiscount() '  ../ssi/functions_accounts
		if discountPercent <> 0 and displayDiscount then
	'		Response.Write("<tr><td colspan='" & colSpan & "' class='fontMed' align='center'><font color='#cc0000'><b>" & discountName & "</b></font><br>" & discountDesc & "<br>&nbsp;</td></tr>")
			getDiscountText = "<tr><td colspan='" & colSpan & "' align='center'><font color='#" & colorCode & "'><b>" & discountName & "</b></font><br>" & discountDesc & "</td></tr>"
		end if
	end function
	
	sub checkForShippingDiscount() ' shipping discount
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		SQL = "SELECT discounts.discountPercent, discounts.displayDiscount, discounts.discountName, discounts.colorCode, discounts.discountThreshold, discounts.activeRetail, discounts.activePro, discounts.activeInternational FROM discounts WHERE activeRecord=true AND discountType=2 AND (startDate <= #" & date() & "# AND endDate >= #" & date() & "#)"
		rsDBfunction.open SQL, recordsConn, 0, 1
		if not rsDBfunction.bof and not rsDBfunction.eof then ' there is a discount offered
			shipDisplayDiscount = rsDBfunction("displayDiscount")
			shipDiscountPercent = rsDBfunction("discountPercent")
			shipDiscountName = rsDBfunction("discountName")
			colorCode = rsDBfunction("colorCode")
			
			shipDiscountThreshold = rsDBfunction("discountThreshold")
			activeRetail = rsDBfunction("activeRetail")
			activePro = rsDBfunction("activePro")
			activeInternational = rsDBfunction("activeInternational")
		end if
		rsDBfunction.close
		set rsDBfunction = nothing
	end sub
	
	function getShippingDiscountText()' shipping discount
		getShippingDiscountText = ""
		call checkForShippingDiscount() '  ../ssi/functions_accounts
		if shipDisplayDiscount then
	'		Response.Write("<tr class='fontMed'><td colspan='" & colSpan & "' align='center'><font color='#cc0000'><b>" & shipDiscountName & "</b></font><br>&nbsp;</td></tr>")
			getShippingDiscountText = "<tr><td colspan='" & colSpan & "' align='center'><font color='#" & colorCode & "'><b>" & shipDiscountName & "</b></font></td></tr>"
		end if
	end function
%>
