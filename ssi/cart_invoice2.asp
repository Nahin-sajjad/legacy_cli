<%
'	ver 5.1 2/26/2004, 2/10/2007, 4/2/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	The entire invoice will be in the variable: invoiceHtml

'	Shopping cart session vars:
'	session("cartItem") ' number of items in cart
'	session("itemID") 1-10 ex. itemID1
'	session("itemQ") 1-10
'	session("itemPrice") 1-10

'	If orderID = "" or 0 this is a new order, session invoice and cart vars MUST BE SET
'	If orderID > 0 then customer account information will SET by this routine from the database

	Response.Buffer = true
'	if not session("memberAccess") then Response.Redirect("account_login.asp?task=logout")

%>

	<!--#include file='dbconn.asp'-->

	<!--#include file="functions_extras.asp"-->
	<!-- currencyTest -->
	<!-- getCountryName -->

	<!--#include file='functions_accounts.asp'-->
	<!-- getInvoiceTotals -->
	<!-- getShippingInfo -->
	<!-- checkForDiscount -->

	<!--#include file="functions_products.asp"-->
	
<%

'	+++++	Define page vars
'	invoiceTableWidth =  ' set in parent page (600 for invoice display, 530 - extraWidth in cart_order_review)
	invoiceColSpan =  2

'	account.ID always must be passed in from the parent page

'	shipMethodID passed in from parent page or set by this page
'	poNum passed in from parent page or set by this page
'	comments passed in from parent page or set by this page

'	pageType set or default will be 'order'
	if pageType <> "Invoice" then pageType = "Order"

'	+++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	cart_invoice code
	pageTitle = application("companyName") & " " & lcase(pageType)& " "
	
	barColor = "#CBE1FC"
	textInBarColor = "#000000"'"#666666"
	
	hrHtml = "<tr><td colspan='" & invoiceColSpan & "' height='2' bgcolor='#999999'></td></tr>" & chr(10)
	openTable = "<div align='center'><center><table class='fontMedPO' border='0' cellpadding='0' cellspacing='0' width='" & invoiceTableWidth & "'>"
'	openTable = "<div align='center'><center><table class='fontMedPO' border='0' cellpadding='0' cellspacing='0' width='100%'>"
	closeTable = "</table></center></div>" & chr(10)
	
	dim items()' array for itemID, qty, and price and name
'	redim items(application("cartSize"),8)' 0 = itemID, 1 = itemQty, 2 = itemPrice, 3 = itemName, 4=itemWholesaleCost, 5=shipCost,6=itemWeight, 7=itemNum, 8=itemPriceText
	redim items(application("cartSize"),8)' 0 = itemID, 1 = itemQty, 2 = itemPrice, 3 = itemName, 4=itemWholesaleCost, 5=shipCost,6=itemWeight, 7=itemNum, 8=itemPriceText
	Set rsDB = Server.CreateObject("ADODB.Recordset")
	
	allDigitalOrder = false ' 2/11/7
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
			dateAdded = rsDB("dateAdded") ' date order added
			invoiceID = rsDB("ID")
			groupCode = rsDB("groupCode") ' asi specific
			allDigitalOrder = rsDB("allDigitalOrder")

			orderTypeID = rsDB("orderTypeID")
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
					items(cartItem,2) = rsDB("itemPrice")
					
					items(cartItem,3) = rsDB("itemName")
					items(cartItem,4) = rsDB("itemWholesaleCost")
					items(cartItem,5) = rsDB("shipCost")
					items(cartItem,6) = rsDB("itemWeight")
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
		
		else ' orderID = 0 - New order
			orderTypeID = 1 ' default to full price
'			get from previous
			if session("memberAccess") then
				SQL = "SELECT groupInfo.orderTypeID FROM groupInfo WHERE ID=" & session("memberID")
'				Response.Write("<br>SQL=" & SQL)
				rsDB.open SQL, recordsConn,0,1
				if not rsDB.BOF and not rsDB.EOF then orderTypeID = rsDB("orderTypeID")
				rsDB.close				
			end if
			
			poNum = session("poNum") ' set on cart_order_shipping_update.asp
			terms = ""
			
			shipMethodID = session("shipMethodID") ' set on cart_order_shipping_update.asp
			comments = session("comments") ' set on cart_order_shipping_update.asp
			
			invoiceID = ID ' set in parent page
			
			cartItem = session("cartItem") ' application("cartSize")
			tempSubTotal = 0
			for counter = 1 to cartItem ' set cart array from cart session vars and items db table
				if session("itemID" & counter ) <> "" then
			'		SQL = "SELECT items.proPrice, items.itemNum, items.itemName, items.itemRetailPrice, items.itemWholesaleCost, items.clearanceItem, items.clearancePrice, items.shipCost, items.itemWeight FROM items WHERE itemID=" & session("itemID" & counter ), productsConn, 0,1 ' to orderDetails table
					SQL = "SELECT items.itemNum, items.itemName, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.itemPrice6, items.itemWholesaleCost, items.clearanceItem, items.clearancePrice, items.shipCost, items.itemWeight FROM items WHERE itemID=" & session("itemID" & counter )
			'		SQL = "SELECT items.itemID, items.catID, items.supplierID, items.itemNum, items.itemName, items.activeRecord, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.clearancePrice, items.clearanceItem, items.itemStock, category.categoryName FROM items LEFT JOIN category ON items.catID=category.catID " & SQLsearch
					rsDB.Open SQL, productsConn, 0,1
					
					if not rsDB.bof and not rsDB.eof then
						items(counter,0) = session("itemID" & counter )
						items(counter,1) = session("itemQ" & counter )
						
'						get item price - check if item is on clearance
			'			items(counter,2) = getPrice(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))'  ssi/functions_products
			'			items(counter,8) = getPriceText(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))'  ssi/functions_products
					
						orderTypes(1,0) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
						orderTypes(1,1) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
						orderTypes(1,2) = currencyTest(rsDB("itemPrice2")) ' functions_record_display
						orderTypes(1,3) = currencyTest(rsDB("itemPrice3")) ' functions_record_display
						orderTypes(1,4) = currencyTest(rsDB("itemPrice4")) ' functions_record_display
						orderTypes(1,5) = currencyTest(rsDB("itemPrice5")) ' functions_record_display
						orderTypes(1,6) = currencyTest(rsDB("itemPrice6")) ' functions_record_display
						orderTypes(1,7) = orderTypes(1,1)
						items(counter,2) = 0 ' price number
						if isNumeric(orderTypes(1,orderTypeID)) then items(counter,2) = cDbl(orderTypes(1,orderTypeID))
						items(counter,8) = currencyTest(items(counter,2)) ' price text
										
						items(counter,3) = rsDB("itemName")
						if rsDB("clearanceItem") then items(counter,3) = rsDB("itemName") & " (sale price)"
					
						items(counter,4) = rsDB("itemWholesaleCost")
						items(counter,5) = rsDB("shipCost")
						items(counter,6) = rsDB("itemWeight")
						items(counter,7) = rsDB("itemNum")

'						update cart session price with current price from db					
						session("itemPrice" & counter ) = items(counter,2) ' update price in cart if needed
						
						tempSubTotal = tempSubTotal + (items(counter,1)*items(counter,2))
					end if
					rsDB.close
				end if
			next
			
			originalShipCostTotal = null
			originalSalesTax = null

'			order adjustment
			adjAmount = 0
			adjText = null
			
'			Check for site-wide sale - If new order only
			displayDiscount = false
			discountPercent = 0
			discountName = ""
			colorCode = ""
	'		call checkForDiscount() '  ssi/functions_accounts

	end if ' orderID > 0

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
	billTo = billTo & "<br>&nbsp;&nbsp;<a href='mailto:" & email & "' class='linkMed'>" & email & "</a></td>" & chr(10)

	if shipCountry <> "840" then shipCountryName = "<br>&nbsp;&nbsp;" & getCountryName(shipCountry)
	shipTo = "<td align='left' valign='top'><img src='" & getServerImageUrl() & application("cartFolder") & "/images/cart/cart_shipto.gif' width='90' height='25' alt='Ship to:'>"
	if not isNull(companyName) then shipTo = shipTo & "<br>&nbsp;&nbsp;" & companyName
	if not isNull(shipName) then shipTo = shipTo & "<br>&nbsp;&nbsp;" & shipName
	if not isNull(shipAdd) then shipTo = shipTo & "<br>&nbsp;&nbsp;" & shipAdd
	if not isNull(shipAdd2) then shipTo = shipTo & "<br>&nbsp;&nbsp;" & shipAdd2
	shipTo = shipTo & "<br>&nbsp;&nbsp;" & shipCity & ",&nbsp;" & shipState & "&nbsp;&nbsp;" & shipZip & shipCountryName
	if not isNull(poNum) then shipTo = shipTo & "<br>&nbsp;&nbsp;<b>PO#: " & poNum & "</b>"
	shipTo = shipTo & "</td></tr>" & chr(10)

'	Invoice pricing rate info note line
	if not isNumeric(orderTypeID) or orderTypeID = "" or isNull(orderTypeID) then orderTypeID = 7 ' error
	orderTypeText = "This is a " & orderTypes(0,orderTypeID) & " priced order"
'	asi specific
 	if not isNull(groupCode) and isNumeric(groupCode) and groupCode <> "" then orderTypeText = orderTypeText & " for group " & groupCode & ".<br>All invoice payments due within 30 days, after which a 15% late fee will be applied."
'	asi specific
 	if allDigitalOrder then orderTypeText = orderTypeText & "<br>All items in this order are digital media, no shipping is required."
	
	theRateHtml = "<tr class='fontMedPO'><td colspan='" & invoiceColSpan & "' align='center' colspan='2'>&nbsp;<br>" & orderTypeText & "<br>&nbsp;</td></tr>" ' functions_accounts
	
'	block1 = openTable & "<tr><td width='" & invoiceTableWidth/2 & "'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='" & invoiceTableWidth/2 & "' height='2'></td><td width='" & invoiceTableWidth/2 & "'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='" & invoiceTableWidth/2 & "' height='2'></td></tr>" & chr(10)
	''block1 = openTable &	"  <tr><td width='50%'></td>" & chr(10)
	block1 = openTable 
	'block1 = block1 &		"    <td width='50%'></td></tr>" & chr(10)
	'block1 = block1 & billTo & shipTo  & theRateHtml & closeTable
	block1 = block1 & billTo & theRateHtml & closeTable

	invoiceColSpan = 3
	
'	Order # and date
	orderNumLink = "&nbsp;"
	if isNumeric(orderID) and orderID > 0 then orderNumLink = "<b>Order #" & orderID & "</b>"

'	Terms
	termsText = ""
	if terms <> "" and not isNull(terms) then termsText = "Terms: " & terms
	
'	block2Html = "<tr><td width='" & (invoiceTableWidth-160)/2 & "'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='" & (invoiceTableWidth-160)/2 & "' height='1'></td><td width='160'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='160' height='1'></td><td width='" & (invoiceTableWidth-160)/2 & "'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='" & (invoiceTableWidth-160)/2 & "' height='1'></td></tr>" & chr(10)
	'block2Html = "<tr><td width='35%'></td><td width='30%'></td><td width='35%'></td></tr>" & chr(10)
	block2Html = block2Html & "<tr class='fontMedPO'><td><font color='" & textInBarColor & "'>" & orderNumLink & "</font></td>"
	block2Html = block2Html & "	<td align='center'><font color='" & textInBarColor & "'><b>" & termsText & "</b></font></td>"
	block2Html = block2Html & "	<td align='right'><font color='" & textInBarColor & "'><b>" & pageType & " date " & dateAdded & "</b></font></td></tr>"
	block2Html = block2Html & "<tr><td style='background-color: #CBE1FC; border: #666666; border-style: solid; border-width: 1px;' colspan='" & invoiceColSpan & "'>&nbsp;</td></tr>"
	block2Html = block2Html & "<tr><td colspan='" & invoiceColSpan & "'>&nbsp;</td></tr>"
	block2 = openTable & block2Html & closeTable
	
'	items list table
	invoiceColSpan = 5
	hrHtml = "<tr><td colspan='" & invoiceColSpan & "'><br></td></tr>" & chr(10)
	itemsHeader =				"<table class='fontMedPO' border='0' cellpadding='0' cellspacing='0' width='" & invoiceTableWidth & "''><tr>" & chr(10)
	itemsHeader = itemsHeader & "<td></td>" & chr(10)
	itemsHeader = itemsHeader & "<td></td>" & chr(10)
	itemsHeader = itemsHeader & "<td></td>" & chr(10)
	itemsHeader = itemsHeader & "<td></td>" & chr(10)
	itemsHeader = itemsHeader & "<td></td>" & chr(10)
	itemsHeader = itemsHeader & "</tr>" & chr(10)
'	itemsHeader = "<tr><td width='40'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='40' height='1'></td><td width='100'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='100' height='1'></td><td width='" & invoiceTableWidth-300 & "'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='" & invoiceTableWidth-300 & "' height='1'></td><td width='80'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='80' height='1'></td><td width='80'><img src='" & getServerImageUrl() & "/images/spacer.gif' width='80' height='1'></td></tr>" & chr(10)
    itemsHeader = itemsHeader & "<tr><td align='center' valign='bottom'><b>QTY</td>" & chr(10)
	itemsHeader = itemsHeader & "<td align='left' valign='bottom'><b>SKU</td>" & chr(10) ' Item #
	itemsHeader = itemsHeader & "<td align='left' valign='bottom'><b>DESCRIPTION</td>" & chr(10) ' Item name
    itemsHeader = itemsHeader & "<td align='right' valign='bottom'><b>UNIT&nbsp;PRICE</td>" & chr(10)
    itemsHeader = itemsHeader & "<td align='right' valign='bottom'><b>TOTAL&nbsp;</td></tr>" & chr(10)
	itemsHeader = itemsHeader & hrHtml
	
	bgColor = "#ffffff"
	
'	list items from shopping cart
	for counter = 1 to cartItem
'		items(c,x): 0 = itemID, 1 = itemQty, 2 = itemPrice, 3 = itemName, 4=itemWholesaleCost, 5=shipCost, 6=itemWeight	, 7=itemNum, 8=htmlPrice
		if items(counter,0) > 0 then
			itemsInfo = itemsInfo & "<tr><td bgcolor='" & bgColor & "' align='center' height='22'>" & items(counter,1) & "</td>" & chr(10)
			itemsInfo = itemsInfo & "<td bgcolor='" & bgColor & "'>" & items(counter,7) & "</td>" & chr(10)
			itemsInfo = itemsInfo & "<td bgcolor='" & bgColor & "'>" & items(counter,3) & "</td>" & chr(10)
			itemsInfo = itemsInfo & "<td bgcolor='" & bgColor & "' align='right'>" & items(counter,8) & "</td>" & chr(10)
			itemsInfo = itemsInfo & "<td bgcolor='" & bgColor & "' align='right'>" & currencyTest((CDbl(items(counter,2)) * CInt(items(counter,1)))) & "</td></tr>" & chr(10)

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
	invoiceTotalNoShipping = getInvoiceTotals(orderID) '  ssi/functions_accounts
	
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
	
	if orderID = 0 then ' check for shipping discount
		shipDisplayDiscount = false
		shipDiscountPercent = 0
		shipDiscountName = ""
		shipDiscountThreshold = 0
		activeRetail = false
		activePro = false
		activeInternational = false
'		call checkForShippingDiscount() '  ssi/functions_accounts
		
'		Does a shipping discount for UPS ground apply?
		applyShipDiscount = false
		if subTotal => shipDiscountThreshold and shipDiscountPercent > 0 then applyShipDiscount = true ' discount applies
	'	if session("proForm") then
	'		if not activePro then applyShipDiscount = false
	'		else
				if not activeRetail then applyShipDiscount = false
	'	end if
		
		if not activeInternational and shipCountry <> 840 then applyShipDiscount = false

'		Create shipping discount for UPS ground only		
		if applyShipDiscount and shipMethodID = 2 then ' shipMethodID=2 is UPS ground
			if shipDiscountPercent = 1 then
				adjAmount = shipCostTotal * -1
				adjText = "Free shipping by UPS ground"
				else
					adjAmount = (shipCostTotal * -1) * shipDiscountPercent
					adjText = "Shipping by UPS ground (%" & shipDiscountPercent*100 & " off)"
			end if
				
			invoiceTotal = invoiceTotal + adjAmount
		end if
	end if
	
'	+++++	Generate html for invoice totals display
'	generate merchandise total and discount html if needed
	discountPercentHtml = ""
	if discountPercent <> 0 then
'		update taxableTotal
		taxableTotal = subTotal - round((subTotal * discountPercent),2)
		discountPercentHtml = "<tr><td colspan='4' align='right'> Merchandise total:&nbsp;</td><td align='right'>" & currencyTest(subTotal) & "</font></td></tr>" & chr(10)
		discountPercentHtml = discountPercentHtml & "<tr><td colspan='4' align='right'>" & discountName & " discount:&nbsp;</td><td align='right'>-" & currencyTest(round(subTotal * discountPercent,2)) & "</font></td></tr>" & chr(10)
		discountPercentHtml = discountPercentHtml & hrHtml
	end if
	
'	generate taxable total line html : taxableTotal = subTotal - (subTotal * discountPercent)
	taxableTotalHtml = "<tr><td colspan='4' align='right'>Subtotal:&nbsp;</td><td align='right'>" & currencyTest(taxableTotal) & "</td></tr>" & chr(10)
'	taxableTotalHtml = "<tr><td colspan='4' align='right'>Taxable total:&nbsp;</font></td><td align='right'>" & currencyTest(taxableTotal) & "</font></td></tr>" & chr(10)

'	generate salesTax html if needed	
	if salesTax > 0 then
		salesTaxHtml = "<tr><td colspan='4' align='right'>" & salesTaxHtml & "</td><td align='right'>" & currencyTest(salesTax) & "</td></tr>" & chr(10)
		else
			salesTaxHtml = ""' the text is set in the getInvoiceTotals() function ssi/functions_accounts
	end if

	shippingInfoHtml = "<tr><td colspan='4' align='right'>" & shippingInfoHtml & "</td><td align='right'>" & currencyTest(shipCostTotal) & "</td></tr>" & chr(10)

'	orderSubTotal = invoice total before any order adjustments (adjAmount)
	orderSubTotal = taxableTotal + salesTax + shipCostTotal
	
	if adjAmount <> 0 then
		adjAmountInfoHtml = hrHtml & "<tr><td colspan='4' align='right' valign='bottom'>Sub total:&nbsp;</td><td align='right' valign='bottom'>" & currencyTest(orderSubTotal) & "</td></tr>" & chr(10)
		adjAmountInfoHtml = adjAmountInfoHtml & "<tr><td colspan='4' align='right' valign='bottom'>Order adjustment (" & adjText & "):&nbsp;</td><td align='right' valign='bottom'>" & currencyTest(adjAmount) & "</td></tr>" & chr(10)
	end if
	
	orderTotalHtml = hrHtml & "<tr class='fontMedPO'><td colspan='4' align='right'><b>Total Due:</b>&nbsp;</td><td align='right'><b>" & currencyTest(invoiceTotal) & "</b></td></tr>" & chr(10)
'	orderTotalHtml = hrHtml & "<tr class='fontMedPO'><td colspan='4' align='right'><b>" & pageType & " total:</b>&nbsp;</font></td><td align='right'><b>" & currencyTest(invoiceTotal) & "</b></font></td></tr>" & chr(10)

'	generate footer with company address info
	footer = openTable & "<tr><td align='center'>"
	footer = footer & "<small>" & Application("companyName") & " | " & Application("companyAddress") & " | " & Application("cityStateZip") & "<br>" & Application("phoneNum") & " | "
	if application("phoneNumTollFree") <> "" then footer = footer & "Toll free: " & application("phoneNumTollFree") & " | "
	if application("faxNum") <> "" then footer = footer & "Fax: " & application("faxNum") & "<br>"
	footer = footer & "<a href='mailto:" & Application("mainEmail") & "?subject=" & Application("domainName") & ":' class='linkMed'>" & Application("mainEmail") & "</a> | "
	footer = footer & "<a href='http://www." & Application("domainName") & "' class='linkMed' target='_blank'>www." & Application("domainName") & "</a><br>"
	footer = footer & "</td></tr>" & chr(10) & closeTable

'	assemble html ' 2/11/7
	block4 = discountPercentHtml & taxableTotalHtml & salesTaxHtml & shippingInfoHtml & adjAmountInfoHtml & orderTotalHtml

'	Add attached Assessments if available
	SQL = "SELECT orderassessments.* FROM records.orderassessments WHERE orderID=" & orderID & " ORDER BY ID ASC"
	Set rsDB = Server.CreateObject("ADODB.Recordset")
	rsDB.Open SQL, recordsConn,1,1
	if not rsDB.BOF and not rsDB.EOF then
		block4 = block4 & "<tr><td colspan='5'>&nbsp;<br><b>Assessments included on this invoice:</b>" & chr(10)
		while not rsDB.eof
			block4a = block4a & ( rsDB("invID") & " (" & rsDB("lblversion") & "), ")
			rsDB.MoveNext
		wend
		block4a = LEFT(block4a, (LEN(block4a)-2)) 'remove last comma and space
		block4 = block4 & block4a & "</td></tr>" & chr(10)
	end if

'	Add comments if available
	if not isNull(comments) then block4 = block4 & "<tr><td colspan='5'>&nbsp;<br><b>Comments:</b>&nbsp;" & comments & "</b></td></tr>" & chr(10)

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
%>