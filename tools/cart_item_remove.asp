<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true

	cartIndex = Int(Request.QueryString("cartIndex"))' item to be removed
	
	cartSize = application("cartSize") ' allowable number of items
	cartItem = Session("cartItem") ' # of items in cart

	Session("itemID" & cartIndex ) = ""
	Session("itemQ" & cartIndex ) = 0
	Session("itemPrice" & cartIndex ) = 0

	if cartIndex = 1 and cartItem = 1 then ' only one item in cart
		Session("cartItem") = 0
		else
		if cartIndex = cartItem then ' this is the last item being removed
			Session("cartItem") = cartItem - 1
			else ' remove item and move others 'down'
				for c = cartIndex + 1 to cartItem
					Session("itemID" & cartIndex ) = Session("itemID" & c )
					Session("itemQ" & cartIndex ) = Session("itemQ" & c )
					Session("itemPrice" & cartIndex ) = Session("itemPrice" & c )
					cartIndex = cartIndex + 1
				next
				Session("itemID" & cartIndex ) = ""
				Session("itemQ" & cartIndex ) = 0
				Session("itemPrice" & cartIndex ) = 0
				
				Session("cartItem") = cartItem - 1

		end if ' last item
	end if ' only one item

	Response.Redirect("cart_display.asp")
%>
