<!--#include virtual='/ssi/functions_formatting.asp'-->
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
'	getInvoiceTotalsV2()
'	getShippingInfo()
'	checkForDiscount()
'	getDiscountText()
'	checkForShippingDiscount()
'	getShippingDiscountText()


'	Subs:
'	

'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	++++++	Set up orderTypes array: Hard code or use orderTypes table
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	++++++	Used in orders_edit.asp, orders_item_lookup.asp, cart_invoice.asp, functions_accounts
'			Will set orderTypeCount if db driven
	dim orderTypes()
	orderTypeCount = 6
'	set rsDBfunction = Server.CreateObject("ADODB.Recordset")
'	rsDBfunction.Open "SELECT orderTypes.orderTypeID, orderTypes.orderType FROM orderTypes WHERE orderTypeID > 0 ORDER BY orderTypeID", recordsConn, 1,1
'	if not rsDBfunction.bof and not rsDBfunction.eof then ' types found
'		orderTypeCount = rsDBfunction.recordCount
		redim orderTypes(1,orderTypeCount+1)

'		while not rsDBfunction.eof		
'			orderTypes(0,rsDBfunction("orderTypeID")) = rsDBfunction("orderType")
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
'	++++++	end orderTypes array code
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
	
	
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	++++++	Set up prices pricing schedule array: Temporary hard code, use db later
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	Used in tools/groups_request_submit.asp and admin/orders_edit.asp
	dim prices(15,6) ' 0,=name, 1=ASI rate, 2=OASI rate, 3=ASSET rate, 4=Double rate, 5=kit cost, 6=ASI 360, 7=A-ASI, 8=A-OASI, 9=A-ASI 360, 10=Triple ASI/OASI, 11=Double ASI 360, 12=Asset-T, 13=Asset-P
	dim itemNumTxt(15)
	dim itemNameTxt(15)
	prices(0,1) = "For-Profit (consultants)"
	prices(1,1) = 75 ' ASI 1-200 (201-500=$65, >500=$55)
	prices(2,1) = 75 ' OASI 1-200 (201-500=$65, >500=$55)
	prices(3,1) = 200 ' Asset All $200 + $20/candidate
	prices(4,1) = 137 ' ASI & OASI (double) 1-200 (201-500=$118, >500=$100)
	prices(5,1) = 70 ' Starter Kit
	prices(6,1) = 75 ' ASI 360
	prices(7,1) = 99 ' A-ASI
	prices(8,1) = 99 ' A-OASI
	prices(9,1) = 99 ' A-ASI 360
	prices(10,1) = 99 ' TRIPLE ASI/OASI
	prices(11,1) = 99 ' DOUBLE ASI 360
	prices(12,1) = 200 ' Asset-T All $200 + $20/candidate
	prices(13,1) = 200 ' Asset-P All $200 + $20/candidate
	
	prices(0,2) = "Non-Profit Organization"
	prices(1,2) = 35 ' ASI All $35
	prices(2,2) = 35 ' OASI All $35
	prices(3,2) = 120 ' ASSET All $120 + $10/candidate
	prices(4,2) = 64 ' ASI & OASI (double) All $64
	prices(5,2) = 55 ' Starter Kit
	prices(6,2) = 35 ' ASI 360
	prices(7,2) = 99 ' A-ASI
	prices(8,2) = 99 ' A-OASI
	prices(9,2) = 99 ' A-ASI 360
	prices(10,2) = 99 ' TRIPLE ASI/OASI
	prices(11,2) = 99 ' DOUBLE ASI 360
	prices(12,2) = 120 ' Asset-T All $120 + $10/candidate
	prices(13,2) = 120 ' Asset-P All $120 + $10/candidate
	
	prices(0,3) = "Government"
	prices(1,3) = 55 ' ASI 1-200 (201-500=$45, >500=$35)
	prices(2,3) = 55 ' OASI 1-200 (201-500=$45, >500=$35)
	prices(3,3) = 125 ' ASSET All $125 + $15/candidate
	prices(4,3) = 100 ' ASI & OASI (double) 1-200 (201-500=$82, >500=$64)
	prices(5,3) = 55 ' Starter Kit
	prices(6,3) = 40 ' ASI 360
	prices(7,3) = 99 ' A-ASI
	prices(8,3) = 99 ' A-OASI
	prices(9,3) = 99 ' A-ASI 360
	prices(10,3) = 99 ' TRIPLE ASI/OASI
	prices(11,3) = 99 ' DOUBLE ASI 360
	prices(12,3) = 125 ' Asset-T All $125 + $15/candidate
	prices(13,3) = 125 ' Asset-P All $125 + $15/candidate
	
	prices(0,4) = "Claremont Graduate University Student"
	prices(1,4) = 10 ' ASI 1-200 (201-500=$9, >500=$8)
	prices(2,4) = 10 ' OASI 1-200 (201-500=$9, >500=$8)
	prices(3,4) = 100 ' ASSET All $100 + $5/candidate
	prices(4,4) = 18 ' ASI & OASI (double) 1-200 (201-500=$17, >500=$16)
	prices(5,4) = 0 ' Starter Kit - Not avaiable
	prices(6,4) = 10 ' ASI 360
	prices(7,4) = 99 ' A-ASI
	prices(8,4) = 99 ' A-OASI
	prices(9,4) = 99 ' A-ASI 360
	prices(10,4) = 99 ' TRIPLE ASI/OASI
	prices(11,4) = 99 ' DOUBLE ASI 360
	prices(12,4) = 100 ' Asset-T All $100 + $5/candidate
	prices(13,4) = 100 ' Asset-P All $100 + $5/candidate
	
	prices(0,5) = "Professional Researcher"
	prices(1,5) = 55 ' ASI 1-200 (201-500=$45, >500=$35)
	prices(2,5) = 55 ' OASI 1-200 (201-500=$45, >500=$35)
	prices(3,5) = 125 ' ASSET All $125 + $15/candidate
	prices(4,5) = 100 ' ASI & OASI (double) 1-200 (201-500=$82, >500=$64)
	prices(5,5) = 55 ' Starter Kit
	prices(6,5) = 40 ' ASI 360
	prices(7,5) = 99 ' A-ASI
	prices(8,5) = 99 ' A-OASI
	prices(9,5) = 99 ' A-ASI 360
	prices(10,5) = 99 ' TRIPLE ASI/OASI
	prices(11,5) = 99 ' DOUBLE ASI 360
	prices(12,5) = 125 ' Asset-T All $125 + $15/candidate
	prices(13,5) = 125 ' Asset-P All $125 + $15/candidate
	
	prices(0,6) = "Non-CGU Student"
	prices(1,6) = 20 ' ASI 1-200 (201-500=$18, >500=$16)
	prices(2,6) = 20 ' OASI 1-200 (201-500=$18, >500=$16)
	prices(3,6) = 100 ' ASSET All $100 + $5/candidate
	prices(4,6) = 36 ' ASI & OASI (double) 1-200 (201-500=$33, >500=$29)
	prices(5,6) = 55 ' Starter Kit
	prices(6,6) = 20 ' ASI 360
	prices(7,6) = 99 ' A-ASI
	prices(8,6) = 99 ' A-OASI
	prices(9,6) = 99 ' A-ASI 360
	prices(10,6) = 99 ' TRIPLE ASI/OASI
	prices(11,6) = 99 ' DOUBLE ASI 360
	prices(12,6) = 100 ' ASSET All $100 + $5/candidate
	prices(13,6) = 100 ' ASSET All $100 + $5/candidate
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	++++++	end prices array code
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
	
	'update prices based on database level pricing list
	set rsProd = Server.CreateObject("ADODB.Recordset")
	prodSQL = "select itemID, itemNum, itemName"
	prodSQL = prodSQL & ", itemRetailPrice, itemPrice2, itemPrice3, itemPrice4,itemPrice5, itemPrice6"
	prodSQL = prodSQL & " from products.items"
	rsProd.Open prodSQL, productsConn,1,3		
	while not rsProd.EOF
		select case rsProd("itemID")
			case 1 'ASI
				itemNumTxt(1)=rsProd("itemNum")
				itemNameTxt(1)=rsProd("itemName")
				prices(1,1)=rsProd("itemRetailPrice")
				prices(1,2)=rsProd("itemPrice2")
				prices(1,3)=rsProd("itemPrice3")
				prices(1,4)=rsProd("itemPrice4")
				prices(1,5)=rsProd("itemPrice5")
				prices(1,6)=rsProd("itemPrice6")
			case 2 'OASI
				itemNumTxt(2)=rsProd("itemNum")
				itemNameTxt(2)=rsProd("itemName")
				prices(2,1)=rsProd("itemRetailPrice")
				prices(2,2)=rsProd("itemPrice2")
				prices(2,3)=rsProd("itemPrice3")
				prices(2,4)=rsProd("itemPrice4")
				prices(2,5)=rsProd("itemPrice5")
				prices(2,6)=rsProd("itemPrice6")
			case 4 'ASSET
				itemNumTxt(3)=rsProd("itemNum")
				itemNameTxt(3)=rsProd("itemName")
				prices(3,1)=rsProd("itemRetailPrice")
				prices(3,2)=rsProd("itemPrice2")
				prices(3,3)=rsProd("itemPrice3")
				prices(3,4)=rsProd("itemPrice4")
				prices(3,5)=rsProd("itemPrice5")
				prices(3,6)=rsProd("itemPrice6")
			case 3 'DOUBLE ASI/OASI
				itemNumTxt(4)=rsProd("itemNum")
				itemNameTxt(4)=rsProd("itemName")
				prices(4,1)=rsProd("itemRetailPrice")
				prices(4,2)=rsProd("itemPrice2")
				prices(4,3)=rsProd("itemPrice3")
				prices(4,4)=rsProd("itemPrice4")
				prices(4,5)=rsProd("itemPrice5")
				prices(4,6)=rsProd("itemPrice6")
			case 11 'STARTER KIT
				itemNumTxt(5)=rsProd("itemNum")
				itemNameTxt(5)=rsProd("itemName")
				prices(5,1)=rsProd("itemRetailPrice")
				prices(5,2)=rsProd("itemPrice2")
				prices(5,3)=rsProd("itemPrice3")
				prices(5,4)=rsProd("itemPrice4")
				prices(5,5)=rsProd("itemPrice5")
				prices(5,6)=rsProd("itemPrice6")
			case 20 'ASI 360
				itemNumTxt(6)=rsProd("itemNum")
				itemNameTxt(6)=rsProd("itemName")
				prices(6,1)=rsProd("itemRetailPrice")
				prices(6,2)=rsProd("itemPrice2")
				prices(6,3)=rsProd("itemPrice3")
				prices(6,4)=rsProd("itemPrice4")
				prices(6,5)=rsProd("itemPrice5")
				prices(6,6)=rsProd("itemPrice6")
			case 27 'A-ASI
				itemNumTxt(7)=rsProd("itemNum")
				itemNameTxt(7)=rsProd("itemName")
				prices(7,1)=rsProd("itemRetailPrice")
				prices(7,2)=rsProd("itemPrice2")
				prices(7,3)=rsProd("itemPrice3")
				prices(7,4)=rsProd("itemPrice4")
				prices(7,5)=rsProd("itemPrice5")
				prices(7,6)=rsProd("itemPrice6")
			case 28 'A-OASI
				itemNumTxt(8)=rsProd("itemNum")
				itemNameTxt(8)=rsProd("itemName")
				prices(8,1)=rsProd("itemRetailPrice")
				prices(8,2)=rsProd("itemPrice2")
				prices(8,3)=rsProd("itemPrice3")
				prices(8,4)=rsProd("itemPrice4")
				prices(8,5)=rsProd("itemPrice5")
				prices(8,6)=rsProd("itemPrice6")
			case 29 'A-ASI 360
				itemNumTxt(9)=rsProd("itemNum")
				itemNameTxt(9)=rsProd("itemName")
				prices(9,1)=rsProd("itemRetailPrice")
				prices(9,2)=rsProd("itemPrice2")
				prices(9,3)=rsProd("itemPrice3")
				prices(9,4)=rsProd("itemPrice4")
				prices(9,5)=rsProd("itemPrice5")
				prices(9,6)=rsProd("itemPrice6")
			case 24 'TRIPLE ASI/OASI
				itemNumTxt(10)=rsProd("itemNum")
				itemNameTxt(10)=rsProd("itemName")
				prices(10,1)=rsProd("itemRetailPrice")
				prices(10,2)=rsProd("itemPrice2")
				prices(10,3)=rsProd("itemPrice3")
				prices(10,4)=rsProd("itemPrice4")
				prices(10,5)=rsProd("itemPrice5")
				prices(10,6)=rsProd("itemPrice6")
			case 25 'DOUBLE ASI 360
				itemNumTxt(11)=rsProd("itemNum")
				itemNameTxt(11)=rsProd("itemName")
				prices(11,1)=rsProd("itemRetailPrice")
				prices(11,2)=rsProd("itemPrice2")
				prices(11,3)=rsProd("itemPrice3")
				prices(11,4)=rsProd("itemPrice4")
				prices(11,5)=rsProd("itemPrice5")
				prices(11,6)=rsProd("itemPrice6")
			case 30 'Asset-T
				itemNumTxt(12)=rsProd("itemNum")
				itemNameTxt(12)=rsProd("itemName")
				prices(12,1)=rsProd("itemRetailPrice")
				prices(12,2)=rsProd("itemPrice2")
				prices(12,3)=rsProd("itemPrice3")
				prices(12,4)=rsProd("itemPrice4")
				prices(12,5)=rsProd("itemPrice5")
				prices(12,6)=rsProd("itemPrice6")
			case 31 'Asset-P
				itemNumTxt(13)=rsProd("itemNum")
				itemNameTxt(13)=rsProd("itemName")
				prices(13,1)=rsProd("itemRetailPrice")
				prices(13,2)=rsProd("itemPrice2")
				prices(13,3)=rsProd("itemPrice3")
				prices(13,4)=rsProd("itemPrice4")
				prices(13,5)=rsProd("itemPrice5")
				prices(13,6)=rsProd("itemPrice6")
			case 35 'DOUBLE ASI
				itemNumTxt(14)=rsProd("itemNum")
				itemNameTxt(14)=rsProd("itemName")
				prices(14,1)=rsProd("itemRetailPrice")
				prices(14,2)=rsProd("itemPrice2")
				prices(14,3)=rsProd("itemPrice3")
				prices(14,4)=rsProd("itemPrice4")
				prices(14,5)=rsProd("itemPrice5")
				prices(14,6)=rsProd("itemPrice6")
			case 36 'DOUBLE OASI
				itemNumTxt(15)=rsProd("itemNum")
				itemNameTxt(15)=rsProd("itemName")
				prices(15,1)=rsProd("itemRetailPrice")
				prices(15,2)=rsProd("itemPrice2")
				prices(15,3)=rsProd("itemPrice3")
				prices(15,4)=rsProd("itemPrice4")
				prices(15,5)=rsProd("itemPrice5")
				prices(15,6)=rsProd("itemPrice6")
		end select
		rsProd.MoveNext
	wend
	rsProd.close
	set rsProd = nothing

'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	++++++	Add ASI,OASI,Double,ASSET and starter kit items to cart system: Used in tools/groups_request_submit.asp and admin/orders_edit.asp
'	++++++	1=ASI rate, 2=OASI rate, 3=ASSET rate, 4=Double rate, 5=kit cost, 6=ASI 360, 7=A-ASI, 8=A-OASI, 9=A-ASI 360, 10=Triple ASI/OASI, 11=Double ASI 360
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
	function inventoryToCart(subOrderTypeID,subAsiCount,subOasiCount,subDoubleCount,subAssetCount,subAssetTaskCount,subAssetPosCount,subEvaluatorCount,subStarterKit,subAspAsiCount,subAspOasiCount,subAspEvalCount,subTripleCount,subDouble360Count)
		subAllDigitalOrder = 1
		session("cartItem") = 0
		if subAsiCount > 0 then ' asiCount / asiUsers switch
			session("cartItem") = session("cartItem") + 1
			session("itemID" & session("cartItem")) = "1"
			session("itemNum" & session("cartItem")) = itemNumTxt(1) '"ASI"
			session("itemName" & session("cartItem")) = itemNameTxt(1) '"Individual Instrument (ASI)"
			session("itemQ" & session("cartItem")) = subAsiCount
			session("itemPrice" & session("cartItem")) = prices(1,subOrderTypeID) ' 1=asi
		end if
		
		if subOasiCount > 0 then
			session("cartItem") = session("cartItem") + 1
			session("itemID" & session("cartItem")) = "2"
			session("itemNum" & session("cartItem")) = itemNumTxt(2) '"OASI"
			session("itemName" & session("cartItem")) = itemNameTxt(2) '"Organizational  Instrument (OASI)"
			session("itemQ" & session("cartItem")) = subOasiCount
			session("itemPrice" & session("cartItem")) = prices(2,subOrderTypeID) ' 2=oasi
		end if
		
		'if subDoubleCount > 0 then
			'session("cartItem") = session("cartItem") + 1
			'session("itemID" & session("cartItem")) = "3"
			'session("itemNum" & session("cartItem")) = itemNumTxt(4) '"ASI/OASI"
			'session("itemName" & session("cartItem")) = itemNameTxt(4) '"Double Instrument (ASI & OASI)"
			'session("itemQ" & session("cartItem")) = subDoubleCount
			'session("itemPrice" & session("cartItem")) = prices(4,subOrderTypeID) ' 4=double
		'end if
		
		if subAssetCount > 0 then
			session("cartItem") = session("cartItem") + 1
			session("itemID" & session("cartItem")) = "4"
			session("itemNum" & session("cartItem")) = itemNumTxt(3) '"ASSET"
			session("itemName" & session("cartItem")) = itemNameTxt(3) '"Situational Assesment Technique (ASSET)"
			session("itemQ" & session("cartItem")) = subAssetCount
			session("itemPrice" & session("cartItem")) = prices(3,subOrderTypeID) ' 3=asset
		end if

		if subAssetTaskCount = null then subAssetTaskCount=0
		if isNull(subAssetTaskCount) then subAssetTaskCount=0
		if subAssetTaskCount="" then subAssetTaskCount=0
		if not isNumeric(Trim(subAssetTaskCount)) then subAssetTaskCount=0
		if subAssetTaskCount > 0 then
			session("cartItem") = session("cartItem") + 1
			session("itemID" & session("cartItem")) = "30"
			session("itemNum" & session("cartItem")) = itemNumTxt(12) '"Asset-T"
			session("itemName" & session("cartItem")) = itemNameTxt(12) '"Situational Assesment Technique (Asset-T)"
			session("itemQ" & session("cartItem")) = subAssetTaskCount
			session("itemPrice" & session("cartItem")) = prices(3,subOrderTypeID) ' 3=asset
		end if
		
		if subAssetPosCount = null then subAssetPosCount=0
		if isNull(subAssetPosCount) then subAssetPosCount=0
		if subAssetPosCount="" then subAssetPosCount=0
		if not isNumeric(Trim(subAssetPosCount)) then subAssetPosCount=0
		if subAssetPosCount > 0 then
			session("cartItem") = session("cartItem") + 1
			session("itemID" & session("cartItem")) = "31"
			session("itemNum" & session("cartItem")) = itemNumTxt(13) '"Asset-P"
			session("itemName" & session("cartItem")) = itemNameTxt(13) '"Situational Assesment Technique (Asset-P)"
			session("itemQ" & session("cartItem")) = subAssetPosCount
			session("itemPrice" & session("cartItem")) = prices(3,subOrderTypeID) ' 3=asset
		end if
		
		if subEvaluatorCount > 0 then ' subEvaluatorCount switch
			session("cartItem") = session("cartItem") + 1
			session("itemID" & session("cartItem")) = "20"
			session("itemNum" & session("cartItem")) = itemNumTxt(6) '"360-Evaluator"
			session("itemName" & session("cartItem")) = itemNameTxt(6) '"360&deg; feedback group Evaluator Instrument (360&deg; ASI)"
			session("itemQ" & session("cartItem")) = subEvaluatorCount
			session("itemPrice" & session("cartItem")) = prices(6,subOrderTypeID) ' 1=asi 360 pricing
		end if
		
'		if subStarterKit then
'			session("cartItem") = session("cartItem") + 1
'			session("itemID" & session("cartItem")) = "11"
'			session("itemNum" & session("cartItem")) = itemNumTxt(5) '"ASI-STARTER"
'			session("itemName" & session("cartItem")) = itemNameTxt(5) '"Starter Kit"
'			session("itemQ" & session("cartItem")) = 1
'			session("itemPrice" & session("cartItem")) = prices(5,subOrderTypeID)
'			subAllDigitalOrder = false ' A physical item in order
'		end if

'	++++++	1=ASI rate, 2=OASI rate, 3=ASSET rate, 4=Double rate, 5=kit cost, 6=ASI 360, 7=A-ASI, 8=A-OASI, 9=A-ASI 360, 10=Triple ASI/OASI, 11=Double ASI 360
		
		if subAspAsiCount > 0 then ' subAspAsiCount switch
			session("cartItem") = session("cartItem") + 1
			session("itemID" & session("cartItem")) = "27"
			session("itemNum" & session("cartItem")) = itemNumTxt(7) 'A-asi
			session("itemName" & session("cartItem")) = itemNameTxt(7)
			session("itemQ" & session("cartItem")) = subAspAsiCount
			session("itemPrice" & session("cartItem")) = prices(7,subOrderTypeID)
		end if
		
		if subAspOasiCount > 0 then ' subAspOasiCount switch
			session("cartItem") = session("cartItem") + 1
			session("itemID" & session("cartItem")) = "28"
			session("itemNum" & session("cartItem")) = itemNumTxt(8) 'A-oasi
			session("itemName" & session("cartItem")) = itemNameTxt(8)
			session("itemQ" & session("cartItem")) = subAspOasiCount
			session("itemPrice" & session("cartItem")) = prices(8,subOrderTypeID)
		end if
		
		if subAspEvalCount > 0 then ' subAspEvalCount switch
			session("cartItem") = session("cartItem") + 1
			session("itemID" & session("cartItem")) = "29"
			session("itemNum" & session("cartItem")) = itemNumTxt(9) 'A-asi 360
			session("itemName" & session("cartItem")) = itemNameTxt(9)
			session("itemQ" & session("cartItem")) = subAspEvalCount
			session("itemPrice" & session("cartItem")) = prices(9,subOrderTypeID)
		end if
		
		if subTripleCount > 0 then ' subTripleCount switch
			session("cartItem") = session("cartItem") + 1
			session("itemID" & session("cartItem")) = "24"
			session("itemNum" & session("cartItem")) = itemNumTxt(10) 'triple asi/oasi
			session("itemName" & session("cartItem")) = itemNameTxt(10)
			session("itemQ" & session("cartItem")) = subTripleCount
			session("itemPrice" & session("cartItem")) = prices(10,subOrderTypeID)
		end if
		
		if subDouble360Count > 0 then ' subDouble360Count switch
			session("cartItem") = session("cartItem") + 1
			session("itemID" & session("cartItem")) = "25"
			session("itemNum" & session("cartItem")) = itemNumTxt(11) 'double 360 asi
			session("itemName" & session("cartItem")) = itemNameTxt(11)
			session("itemQ" & session("cartItem")) = subDouble360Count
			session("itemPrice" & session("cartItem")) = prices(11,subOrderTypeID)
		end if

		inventoryToCart = subAllDigitalOrder
	end function
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	++++++	end populate cart code
'	++++++++++++++++++++++++++++++++++++++++++++++++++++++++


'	function getAccountType(subID) ' 1/30/6 account.ID
'		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
'		getAccountType = null
'		if subID <> "" and isNumeric(subID) then
'			subSQL = "SELECT account.accountType FROM records.account WHERE ID=" & subID
'			rsDBfunction.Open subSQL, recordsConn,1,1 ' Get current customer accountType
'			if not rsDBfunction.bof and not rsDBfunction.eof then getAccountType = rsDBfunction("accountType")
'			rsDBfunction.close
'		end if
'		set rsDBfunction = nothing
'	end function

	function getLogAccountType(subID) ' 1/30/6 account.ID
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getLogAccountType = null
		if subID <> "" and isNumeric(subID) then
			subSQL = "SELECT info.orderTypeID FROM log.info WHERE groupCode=" & subID
			rsDBfunction.Open subSQL, logConn,1,1 ' Get current customer accountType
			if not rsDBfunction.bof and not rsDBfunction.eof then getLogAccountType = rsDBfunction("orderTypeID")
			rsDBfunction.close
		end if
		set rsDBfunction = nothing
	end function
	
	function getMemberName(subID) ' 1/30/6 account.ID
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getMemberName = ""
		if subID <> "" and isNumeric(subID) then
			rsDBfunction.Open "SELECT account.firstName, account.lastName FROM records.account WHERE ID=" & subID, recordsConn, 0,1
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
			SQL = "SELECT accountInfo.shipState, accountInfo.shipCountry FROM records.accountInfo WHERE ID=" & subID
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
			SQL = "SELECT accountInfo.shipState, accountInfo.shipCountry FROM records.accountInfo WHERE ID=" & subID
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
			SQL = "SELECT accountInfo.billState, accountInfo.billCountry FROM records.accountInfo WHERE ID=" & subID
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
			SQL = "SELECT orders.ID FROM records.orders WHERE orders.orderID=" & subOrderID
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
			if isNumeric(Trim(session("itemID" & c ))) and session("itemID" & c ) <> "" then
				SQL = "SELECT items.* FROM products.items WHERE itemID=" & session("itemID" & c )
	'			SQL = "SELECT items.itemWholesaleCost, items.shipCost, items.itemWeight, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.itemPrice6 FROM items WHERE itemID=" & session("itemID" & c )
				
				rsDBfunction.open SQL, productsConn,0,1
				if not rsDBfunction.bof and not rsDBfunction.eof then ' item found
					if isNumeric(Trim(session("itemQ" & c ))) then session("itemQ" & c ) = cDbl(session("itemQ" & c )) else session("itemQ" & c ) = 0
					itemsWholesaleTotal = itemsWholesaleTotal + (rsDBfunction("itemWholesaleCost") * session("itemQ" & c ))
					orderTypes(1,0) = currencyTest(rsDBfunction("itemRetailPrice")) ' functions_record_display
					orderTypes(1,1) = currencyTest(rsDBfunction("itemRetailPrice")) ' functions_record_display
					orderTypes(1,2) = currencyTest(rsDBfunction("itemPrice2")) ' functions_record_display
					orderTypes(1,3) = currencyTest(rsDBfunction("itemPrice3")) ' functions_record_display
					orderTypes(1,4) = currencyTest(rsDBfunction("itemPrice4")) ' functions_record_display
					orderTypes(1,5) = currencyTest(rsDBfunction("itemPrice5")) ' functions_record_display
					orderTypes(1,6) = currencyTest(rsDBfunction("itemPrice6")) ' functions_record_display
					orderTypes(1,7) = orderTypes(1,1)
					itemPrice = 0
					if isNumeric(orderTypes(1,orderTypeID)) then itemPrice = cDbl(orderTypes(1,orderTypeID))
					
					'if isNumeric(Trim(session("itemPrice" & c ))) then session("itemPrice" & c ) = cDbl(session("itemPrice" & c )) else session("itemPrice" & c ) = 0
					'subTotal = subTotal + CDbl(session("itemPrice" & c )) * cDbl(session("itemQ" & c ))
					subTotal = subTotal + CDbl(itemPrice) * cDbl(session("itemQ" & c ))

					
						
					shipCostTotal = shipCostTotal + (CDbl(rsDBfunction("shipCost"))* cDbl(session("itemQ" & c )))' application("shippingSystem") = "flatFee" system uses this
					shipWeight = shipWeight + (rsDBfunction("itemWeight") * cDbl(session("itemQ" & c )))' grams
					itemCount = itemCount + session("itemQ" & c )
					orderCount = orderCount + 1
				end if
				rsDBfunction.close
			end if
		next

		subTotal = round(subTotal,2)
		set rsDBfunction = nothing
		
'		generate adjustment text and amount:
		if not isNumeric(Trim(adjAmount)) or adjAmount = "" then adjAmount = 0
		adjAmount=CDbl(adjAmount)	
'		taxableTotal - Tax product total after discount
		if  not isNull(discountPercent) then
			taxableTotal = subTotal - round((subTotal * CDbl(discountPercent)),2) ' (items*quantity) - discount
		else
			taxableTotal = subTotal		
		end if
		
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
		if isNumeric(Trim(shipWeight)) then
			shipWeight = round(shipWeight,0)
			if shipWeight < 1 then shipWeight = 1 ' use at least 1 gram
			else ' there has been an error
				Response.Redirect("/" & application("cartFolder") & "/cart_error.asp?eCode=3&data=" & shipWeight)
		end if

		getInvoiceTotals = taxableTotal + salesTax + CDbl(adjAmount)
	end function

	function getInvoiceTotalsV2(orderID,orderTypeID)
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
'		global session() cart vars must be set
'		global discountPercent must be set
'		global adjAmount must be set
'		global originalSalesTax must be set

'		Vars generated by getInvoiceTotalsV2() routine
		subTotal = 0
		itemsWholesaleTotal = 0
		shipCostTotal = 0
		shipWeight = 0
		salesTax = 0
		
		salesTaxHtml = ""
	
		for each c in invTypes ' get wholesale cost and ship info from DB
			if isNumeric(Trim(session("itemID" & c ))) and session("itemID" & c ) <> "" then
				SQL = "SELECT items.* FROM products.items WHERE itemID=" & session("itemID" & c )
	'			SQL = "SELECT items.itemWholesaleCost, items.shipCost, items.itemWeight, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.itemPrice6 FROM items WHERE itemID=" & session("itemID" & c )
				
				rsDBfunction.open SQL, productsConn,0,1
				if not rsDBfunction.bof and not rsDBfunction.eof then ' item found
					if isNumeric(Trim(session("itemQ" & c ))) then session("itemQ" & c ) = cDbl(session("itemQ" & c )) else session("itemQ" & c ) = 0
					itemsWholesaleTotal = itemsWholesaleTotal + (rsDBfunction("itemWholesaleCost") * session("itemQ" & c ))
					orderTypes(1,0) = currencyTest(rsDBfunction("itemRetailPrice")) ' functions_record_display
					orderTypes(1,1) = currencyTest(rsDBfunction("itemRetailPrice")) ' functions_record_display
					orderTypes(1,2) = currencyTest(rsDBfunction("itemPrice2")) ' functions_record_display
					orderTypes(1,3) = currencyTest(rsDBfunction("itemPrice3")) ' functions_record_display
					orderTypes(1,4) = currencyTest(rsDBfunction("itemPrice4")) ' functions_record_display
					orderTypes(1,5) = currencyTest(rsDBfunction("itemPrice5")) ' functions_record_display
					orderTypes(1,6) = currencyTest(rsDBfunction("itemPrice6")) ' functions_record_display
					orderTypes(1,7) = orderTypes(1,1)
					itemPrice = 0
					if isNumeric(orderTypes(1,orderTypeID)) then itemPrice = cDbl(orderTypes(1,orderTypeID))
					
					'if isNumeric(Trim(session("itemPrice" & c ))) then session("itemPrice" & c ) = cDbl(session("itemPrice" & c )) else session("itemPrice" & c ) = 0
					'subTotal = subTotal + CDbl(session("itemPrice" & c )) * cDbl(session("itemQ" & c ))
					subTotal = subTotal + CDbl(itemPrice) * cDbl(session("itemQ" & c ))

					
						
					shipCostTotal = shipCostTotal + (CDbl(rsDBfunction("shipCost"))* cDbl(session("itemQ" & c )))' application("shippingSystem") = "flatFee" system uses this
					shipWeight = shipWeight + (rsDBfunction("itemWeight") * cDbl(session("itemQ" & c )))' grams
					itemCount = itemCount + session("itemQ" & c )
					orderCount = orderCount + 1
				end if
				rsDBfunction.close
			end if
		next

		subTotal = round(subTotal,2)
		session("subTotal") = subTotal
		set rsDBfunction = nothing
		
'		generate adjustment text and amount:
		if not isNumeric(Trim(adjAmount)) or adjAmount = "" then adjAmount = 0
		adjAmount=CDbl(adjAmount)	
'		taxableTotal - Tax product total after discount
		if  not isNull(discountPercent) then
			taxableTotal = subTotal - round((subTotal * CDbl(discountPercent)),2) ' (items*quantity) - discount
		else
			taxableTotal = subTotal		
		end if
		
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
		if isNumeric(Trim(shipWeight)) then
			shipWeight = round(shipWeight,0)
			if shipWeight < 1 then shipWeight = 1 ' use at least 1 gram
			else ' there has been an error
				Response.Redirect("/" & application("cartFolder") & "/cart_error.asp?eCode=3&data=" & shipWeight)
		end if

		getInvoiceTotalsV2 = taxableTotal + salesTax + CDbl(adjAmount)
	end function
		
	sub getShippingInfo(shipCountry,shipMethodID)'	generate shipping info
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		if isNull(shipMethodID) or shipMethodID = 0 or shipMethodID = "" then shipMethodID = 2 ' default to UPS ground
		
'		Vars generated by getShippingInfo() routine
		shippingInfoHtml = ""
		shippingText = ""
		if isNull(shipCostTotal) or shipCostTotal = "" then shipCostTotal = 0
'		shipCostTotal must be set if using the 'flatFee' shipping system
		
		rsDBfunction.Open "SELECT shipping.shipMethod, shipping.colorCode, shipping.shippingBaseRate, shipping.shippingEachItem, shipping.shippingBaseRateOverseas, shipping.shippingEachItemOverseas, shipping.shippingBaseRateCanada, shipping.shippingEachItemCanada, shipping.shipWeightMultiplier FROM records.shipping WHERE shipMethodID=" & shipMethodID, recordsConn,0,1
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
		SQL = "SELECT discounts.discountPercent, discounts.displayDiscount, discounts.discountName, discounts.colorCode, discounts.discountDesc FROM discounts WHERE activeRecord=true AND discountType=1 AND (startDate <= '" & formatDate(date()) & "' AND endDate >= '" & formatDate(date()) & "')"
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
		SQL = "SELECT discounts.discountPercent, discounts.displayDiscount, discounts.discountName, discounts.colorCode, discounts.discountThreshold, discounts.activeRetail, discounts.activePro, discounts.activeInternational FROM discounts WHERE activeRecord=true AND discountType=2 AND (startDate <= '" & formatDate(date()) & "' AND endDate >= '" & formatDate(date()) & "')"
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
