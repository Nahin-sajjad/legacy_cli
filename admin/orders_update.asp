<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	frameName = "orders"
	
	set rsDB = Server.CreateObject("ADODB.RecordSet")

	if Request.QueryString("task") = "remove" then ' remove selected record(s)
		Set rsDB2 = Server.CreateObject("ADODB.RecordSet")

		for c = 1 to Request.Form.Count '  Search form for records to delete
			ID = Request.Form.Item(c)
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0 then
				SQL = "SELECT itemID, itemQuantity FROM records.orderDetails WHERE orderID=" & ID
				rsDB.Open SQL,recordsConn,0,1
				while not rsDB.EOF ' add items back into stock
					rsDB2.Open "SELECT itemStock FROM products.items WHERE itemID=" & rsDB("itemID"), productsConn , 0, 3
					if not rsDB2.BOF and not rsDB2.EOF then
						itemStock = rsDB2("itemStock") + rsDB("itemQuantity")' add quantity from order back into database
						rsDB2("itemStock") = itemStock
						rsDB2.Update
					end if
					rsDB2.close
					rsDB.MoveNext
				wend
				rsDB.Close
								
				rsDB.Open "UPDATE records.orders SET dateCancelled='" & formatDate(date()) & "' WHERE orderID=" & ID, recordsConn, 0 , 1
				rsDB.Open "UPDATE records.orders SET dateUpdated='" & formatDate(date()) & "' WHERE orderID=" & ID, recordsConn, 0 , 1
				delCount = delCount + 1
			end if
		next
		Set rsDB = Nothing
		Set rsDB2 = Nothing
		Response.Redirect( frameName & ".asp?msgCode=4&search=hold&delCount=" & delCount )
	end if' task = "remove"

	set rsDB = Nothing
	
	Response.Redirect( frameName & ".asp")
	
%>