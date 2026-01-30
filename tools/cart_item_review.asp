<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	menuName = "cart"
	
	itemID = Request.QueryString("itemID")
	if itemID = "" or not isNumeric(itemID) then Response.Redirect( "products_display.asp?msgCode=1&search=hold&eCodeInfo=" & itemID)
	itemID = cInt(itemID)
'	response.redirect("../" & application("itemDisplayFolder") & "/item_" & itemID & ".asp")
'	Let this page display the items for now
'	The cart_item_review.asp page is ranking well for several search terms in Yahoo

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_static.asp'-->

<%
'	+++++	Define page vars
	frameName = "cart_item_review"
	
	pageTitle = "" ' not used
	
	if Request.QueryString("task") = "previousItem" then
		set rsDB = server.CreateObject("ADODB.Recordset")
		rsDB.Open "SELECT items.itemID FROM items WHERE itemID < " & itemID & " AND catID=" & Request.QueryString("catID") & " AND activeRecord=true ORDER BY itemID DESC", productsConn,0,1
		If not rsDB.EOF And not rsDB.BOF then' lower itemID found
			itemID = rsDB("itemID")
			else
				rsDB.Close
				rsDB.Open "SELECT MAX(items.itemID) AS highItemID FROM items WHERE catID=" & Request.QueryString("catID") & " AND activeRecord=true", productsConn,0,1
				If not rsDB.EOF And not rsDB.BOF then' itemID found
					itemID = rsDB("highItemID")
				end if
		end if
		rsDB.Close
		set rsDB = nothing
	end if

	if Request.QueryString("task") = "nextItem" then
		set rsDB = server.CreateObject("ADODB.Recordset")
		rsDB.Open "SELECT items.itemID FROM items WHERE itemID > " & itemID & " AND catID=" & Request.QueryString("catID") & " AND activeRecord=true ORDER BY itemID ASC", productsConn,0,1
		If not rsDB.EOF And not rsDB.BOF then' higher itemID found
			itemID = rsDB("itemID")
			else
				rsDB.Close
				rsDB.Open "SELECT MIN(items.itemID) AS lowItemID FROM items WHERE catID=" & Request.QueryString("catID") & " AND activeRecord=true", productsConn,0,1
				If not rsDB.EOF And not rsDB.BOF then' itemID found
					itemID = rsDB("lowItemID")
				end if
		end if
		rsDB.Close
		set rsDB = nothing
	end if

	
'	if not rsDB("activeRecord") then '  in-active item
'		activeItem = false
'		if not session("passAccess") then ' - redirect if not an admin
'			rsDB.Close
'			set rsDB = Nothing
'			Response.Redirect("cart_error.asp?eCode=8&data=" & itemID )
'		end if
'	end if
	
'	Get static item details full page file - the <title> and meta tags are set
	set fs = CreateObject("Scripting.FileSystemObject")
	serverFileName = server.MapPath("\" & application("itemDisplayFolder") & "\item_" & itemID & ".asp")
'	Response.Write("<br>serverFileName = " & serverFileName)
	if fs.FileExists(serverFileName) then ' get file
		set f = fs.OpenTextFile(serverFileName, 1) ' for reading				
		itemDetailsHtml = f.readAll
		set f = nothing
		else
			set fs = nothing
			Response.Redirect("products_display.asp?msgCode=4&eCodeInfo=" & itemID )
	end if
	set fs = nothing
	if itemDetailsHtml = "" then Response.Redirect("products_display.asp?msgCode=4&eCodeInfo=" & itemID )

	itemDetailsHtml = replace(itemDetailsHtml,"<" & chr(37) & "Response.Buffer = true" & chr(37) & ">","")
	
	bannerPosition = inStr(itemDetailsHtml,"<!--#include virtual='/ssi/banner_cprc.asp'-->")
	footerPosition = inStr(itemDetailsHtml,"<!--#include virtual='/ssi/footer.asp'-->")

	dim newVariable
	'response.write("bannerPosition: " & bannerPosition & "<br>")
	'response.write("footerPosition: " & footerPosition & "<br>")

	if bannerPosition = 0 then
		newVariable = left(itemDetailsHtml,0)
	else
		newVariable = left(itemDetailsHtml,bannerPosition-1)
	end if
	Response.Write(newVariable)
%>
<!--#include virtual='/ssi/banner_cprc.asp'-->
<%
	mainPageHtml = mid(itemDetailsHtml,bannerPosition+40,footerPosition-bannerPosition)
		
	cartIndex = Request.QueryString("cartIndex") ' set if item already in cart and being edited
	qty = 1
	extraAction = ""
	if cartIndex <> "" then ' editing an item from the cart view
		extraAction = "cartIndex=" & cartIndex & "&"
		qty = Int(Request.QueryString("qty"))
'		Response.Write("<br>Qty=" & qty)
		mainPageHtml = replace(mainPageHtml,"value='1' name='quantity'","value='" & qty & "' name='quantity'")
		mainPageHtml = replace(mainPageHtml,"/cart_item_add.asp?","/cart_item_add.asp?" & extraAction)
	end if
	
	Response.Write(mainPageHtml)
	
%>
<!--#include virtual='/ssi/footer.asp'-->
<%
	Response.Write(mid(itemDetailsHtml,footerPosition+40))
%>