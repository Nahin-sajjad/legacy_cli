<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_products.asp'-->

<%

	if Request.QueryString("task") = "updateQuantity" then ' cart item quantities being edited from the cart_display.asp form
		for c = 1 to application("cartSize")
			itemQty = Request.Form("item" & c & "Quantity")
			if not isNumeric(itemQty) or itemQty = "" or itemQty = "0" then itemQty = 1
			Session("itemQ" & c ) = itemQty
		next
		Response.Redirect("cart_display.asp")
	end if ' task = "updateQuantity" 
	
	itemID = Request.QueryString("itemID")
	itemNum = Request.Form("itemNum")
	thePrice = Request.Form("thePrice")
	
'	Response.Write("<br>itemNum=" & itemNum)
'	Response.Write("<br>thePrice=" & thePrice)
	
	quantity = Request.Form("quantity")
	if not isNumeric(quantity) or quantity = "" or quantity = "0" then quantity = 1
	quantity = cInt(quantity)
	if quantity > 1000 then quantity = 1000
	
	if Request.QueryString("add") = "true" then ' direct add to cart from product list
		itemNum = getItemNum( itemID )' ../ssi/functions_products
		quantity = 1
		thePrice = Request.QueryString("thePrice")
	end if
	
	cartIndex = Request.QueryString("cartIndex") ' set if item already in cart and being edited
	okToAdd = true
	
	if cartIndex <> "" then ' cartIndex set if item is being edited
		Session("itemID" & cartIndex ) = itemId
		Session("itemQ" & cartIndex ) = quantity
		else ' cartIndex not set if this is a new item

'			test for duplicate items
			for c = 1 to Session("cartItem")
				if itemID = Session("itemID" & c ) then okToAdd = false
			next
			
			if Session("cartItem") < application("cartSize") and okToAdd then' application("cartSize") = allowable number of items
				Session("cartItem") = Session("cartItem") + 1' # of items in cart

				Session("itemID" & Session("cartItem") ) = itemId
				Session("itemNum" & Session("cartItem") ) = itemNum
				Session("itemQ" & Session("cartItem") ) = quantity
				Session("itemPrice" & Session("cartItem") ) = thePrice	
				else ' the cart is full
				
			end if ' cartsize
			
	end if ' edit item <> ""

	Response.Redirect("cart_display.asp")

%>
