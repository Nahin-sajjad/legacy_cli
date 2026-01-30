<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_products.asp'-->

<%	
	task = Request.QueryString("task")
	
'	+++++	Standard width and height of product images
'	Update in admin/image_browse.asp, admin/image_upload.asp and admin/tools.asp pages
	imageX = 200 ' max width allowed
	imageY = 240 ' max height allowed
	thumbX = 120 ' max thumbnail image width allowed
	thumbY = 140 ' max thumbnail image height allowed
	
	server.ScriptTimeout = 1200 ' 10 minutes
	
'	+++++	Define page vars
	frameName = "tools"
	tableWidth = 600
	colSpan = 2

	pageTitle = "Tools"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")

	sub removeImage(imagePath)
		if fs.FileExists(imagePath) then
			fs.DeleteFile (imagePath)
			iCount = iCount + 1
		end if
'		Response.Write("<tr><TD>imagePath=" & imagePath & "</td></tr>" )
	end sub

	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="javascript">
<!--
	function verifyReset() {
		if (confirm("You are about to reset the session variables used by this website to their default values.  This will cause you to be logged out of the admin area. Do you wish to proceed?")) {
			location.href='../ssi/reset_sessions.asp?redirecturl=../index.asp';
			}
		}// verifyReset()
		
//-->
</script>

<script language="javascript">
<!--
	function verify60dayOldAccountDelete() {
		if ( confirm('This will delete these customer accounts from the database and this action is permanent.  Do you want to proceed?') ) {
			window.location.href = 'tools.asp?task=delete60dayOldAccounts';
			}
		}
	
	function verifyUnpaidOrdersDelete() {
		if ( confirm('This will delete these orders from the database and this action is permanent.  Do you want to proceed?') ) {
			window.location.href = 'tools.asp?task=deleteUnpaidOrders';
			}
		}

	function verifyZeroStockProductsDelete() {
		if ( confirm('This will delete these products from the database and this action is permanent.  Do you want to proceed?') ) {
			window.location.href = 'tools.asp?task=deleteZeroStockProducts';
			}
		}

	function verifyInactiveAccountDelete() {
		if ( confirm('Accounts deleted through the Admin > Customer management system have been set as in-active and not completely removed from the system. This utility will permanently remove all customer information from the database for all customers marked as in-active and this action is permanent.  Do you want to proceed?') ) {
			window.location.href = 'tools.asp?task=deleteInactiveAccounts';
			}
		}

	function verifyCancelledOrdersDelete() {
		if ( confirm('This will delete all orders that have been marked as cancelled from the database and this action is permanent.  Do you want to proceed?') ) {
			window.location.href = 'tools.asp?task=deleteCancelledOrders';
			}
		}
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">
	
</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<%
	if task = "productList" then ' List all products and prices
		tableWidth = 800
		colspan = 6
%>		
	<div align="center"><center>
	<table class="tableStyle2a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
	  <tr class="heading1">
		<td width="<%=tableWidth-20%>"><img src='../images/spacer.gif' width="<%=tableWidth-20%>" height="1"></td>
		<td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
	  </tr>
	  <tr class="heading1">
	    <td align="left" height='26'><%=pageTitle%>&nbsp;Product and price list</td>
	    <td align="right" valign="bottom"><%=pageIconHtml%></td>
	  </tr>
	</table>
	</center></div>
	
	  <div align='center'><center>
	  <table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
		<tr>
		  <td colspan="<%=colspan%>"><font class="fontHeading"><%=application("companyName")%> product list:</font>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<font class="fontSmall">(Print in landscape orientation)</font><br><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"><br>&nbsp;</td>
		</tr>
		<tr>
		  <td width="40"><img src='../images/spacer.gif' width="40" height="1"></td><!-- orderID -->
		  <td width="122"><img src='../images/spacer.gif' width="122" height="1"></td><!-- itemNum -->
		  <td><img src='../images/spacer.gif' width="10" height="1"></td><!-- itemName -->
		  <!--<td width="66"><img src='../images/spacer.gif' width="66" height="1"></td> Wholesale Cost -->
		  <td width="66"><img src='../images/spacer.gif' width="66" height="1"></td><!-- Price  -->
		  <!--<td width="66"><img src='../images/spacer.gif' width="66" height="1"></td> Pro-form Price  -->
		  <td width="30"><img src='../images/spacer.gif' width="30" height="1"></td><!-- Stock -->
		  <td width="90"><img src='../images/spacer.gif' width="90" height="1"></td><!-- Category -->
		  <!--<td width="60"><img src='../images/spacer.gif' width="60" height="1"></td> supplierName  -->
		</tr>
		<tr class="tableHeading">
		  <td align="left" valign="bottom">ID#</td>
		  <td align="left" valign="bottom">Item #</td>
		  <td align="left" valign="bottom">Item name</td><!--
		  <td align="right" valign="bottom">Cost&nbsp;&nbsp;&nbsp;</td>-->
		  <td align="right" valign="bottom">Price&nbsp;&nbsp;&nbsp;</td><!--
		  <td align="right" valign="bottom">Pro&nbsp;&nbsp;&nbsp;</td>-->
		  <td align="center" valign="bottom">Stock</td>
		  <td align="center" valign="bottom">Category</td><!--
		  <td align="center" valign="bottom">Supplier</td>--></tr>
		</tr>
		<tr>
		  <td colspan="<%=colspan%>"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
		</tr>
<%
	'	SQL = "SELECT items.itemID, items.itemNum, items.itemName, items.itemWholesaleCost, items.itemRetailPrice, items.proPrice, items.itemStock, category.categoryName, items.manID, manufacturers.manName, items.supplierID, suppliers.supplierName FROM ((items LEFT JOIN category ON category.catID=items.catID) LEFT JOIN manufacturers ON items.manID=manufacturers.manID) LEFT JOIN suppliers ON items.supplierID=suppliers.supplierID ORDER BY manName,itemNum"
		SQL = "SELECT items.itemID, items.itemNum, items.itemName, items.itemWholesaleCost, items.itemRetailPrice, items.itemStock, category.categoryName, items.manID, manufacturers.manName, items.supplierID, suppliers.supplierName FROM ((items LEFT JOIN category ON category.catID=items.catID) LEFT JOIN manufacturers ON items.manID=manufacturers.manID) LEFT JOIN suppliers ON items.supplierID=suppliers.supplierID ORDER BY manName,itemNum"
'		Response.Write("SQL=" & sql)
		rsDB.Open SQL, productsConn,1,1		
		rCount = rsDB.recordCount
		bg = "tableFont"
		oldManName = ""
		while not rsDB.EOF
			itemID = rsDB("itemID")
			IDlink = "<a href='products_edit.asp?itemID=" & itemID & "' class='tableLink'>" & itemID & "</a>"
			categoryName = rsDB("categoryName")
			if len(categoryName) > 12 then categoryName = left(categoryName,12) & ""
			
			itemNum = rsDB("itemNum")
			itemNumLink = "<a href='products_edit.asp?itemID=" & itemID & "' class='tableLink'>" & itemNum & "</a>"

			itemName = rsDB("itemName")
		'	if len(itemName) > 50 then itemName = left(itemName,49) & ".."
			itemNamelink = "<a href='products_edit.asp?itemID=" & itemID & "' class='tableLink'>" & itemName & "</a>"
			
		'	wCost = currencyTest(rsDB("itemWholesaleCost"))
			rCost = currencyTest(rsDB("itemRetailPrice"))
		'	proPrice = currencyTest(rsDB("proPrice"))
			itemStock = rsDB("itemStock")
			
			manID = rsDB("manID")
			manName = rsDB("manName")
			if not isNull(manName) then
'				if len(manName) > 12 then manName = left(manName,12) & ""
				manNameLink = "<a href='manufacturers_edit.asp?ID=" & manID & "' class='tableHeadingLink'>" & manName & "</a>"
				else
					manName = "Manufacturer unknown"
					manNameLink = "Manufacturer unknown"
			end if

			supplierID = rsDB("supplierID")
			supplierName = rsDB("supplierName")
			if not isNull(supplierName) then
'				supplierName = cStr(supplierName)
				supplierName = left(supplierName,9) & ""
				supplierNameLink = "<a href='suppliers_edit.asp?ID=" & supplierID & "' class='tableLink'>" & supplierName & "</a>"
				else
					supplierName = "n/a"
					supplierNameLink = "n/a"
			end if
			manNameLink = "" ' ASI specific
			
			if bg = "tableFont" then
				bg = "tableFont2"
				else
					bg = "tableFont"
			end if
			
			if manName <> oldManName then
				Response.Write("<tr><td colspan='" & colspan & "' class='fontSmall'>&nbsp;<br><font class='tableHeading'><b>" & manNameLink & "</b></font><br><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
				oldManName = manName
				bg = "tableFont"
			end if
%>
			<tr class="<%=bg%>">
				<td align="right" height="18"><%=IDlink%>&nbsp;</td>
				<td><%=itemNumLink%></td>
				<td><%=itemNamelink%></td><!--
				<td align="right"><%=wCost%>&nbsp;</td>-->
				<td align="right"><%=rCost%>&nbsp;</td><!--
				<td align="right"><%=proPrice%>&nbsp;</td>-->
				<td align="right"><%=itemStock%></td>
				<td>&nbsp;<%=categoryName%></td><!--
				<td>&nbsp;<%=supplierNameLink%></td>-->
			</tr>  
<%		
			rsDB.MoveNext
		wend
		rsDB.close
		set rsDB = Nothing
		
%>
		<tr>
		  <td colspan="<%=colspan%>" class="fontMed"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"><br>There are <%=rCount%> products in the database.<br>&nbsp;<br></td>
		</tr>
	  </table></center>
	  </div>
<%
	end if ' task="productList"
	
	if task = "findOrders" then ' display unpaid orders 60 days or older
		toolTopic = "Unpaid orders 60 days or older"
		noOrderCount = 0
		SQL = "SELECT orders.ID, orders.orderID, orders.dateAdded, account.firstName, account.lastName FROM orders LEFT JOIN account ON orders.ID = account.ID WHERE datePaid IS NULL AND orders.dateAdded < #" & dateSerial(year(date),month(date())-2,day(date())) & "# ORDER BY orders.dateAdded DESC"
		rsDB.open SQL, recordsConn,0,1
		if not rsDB.BOF and not rsDB.EOF then
			msgText = "These orders are older than " & dateSerial(year(date),month(date())-2,day(date())) & " (60 days) and have not been paid for:<br>&nbsp;"
			while not rsDB.eof
				fullName = rsDB("firstName") & " " & rsDB("lastName")
				if fullName = " " then
					fullNameLink = "Unknown"
					else
						fullNameLink = "<a href='accounts_edit.asp?ID=" & rsDB("ID") & "' class='linkMed'>" & fullName & "</a>"
				end if
				msgText = msgText & "<br><a href='orders_edit.asp?orderID=" & rsDB("orderID") & "' class='linkMed'>Order # " & rsDB("orderID") & "</a> from " & rsDB("dateAdded") & " for " & fullNameLink
				noOrderCount = noOrderCount + 1
				rsDB.movenext
			wend
			msgText = msgText & "<br>&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:verifyUnpaidOrdersDelete();' class='linkMed'>Click here to delete these " & noOrderCount & " orders permanently</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"
			else ' no records
				msgText = msgText & "There are no unpaid orders older than 60 days.<br><font color='#990000'>No actions were taken.</font>"
		end if
		rsDB.close
	end if ' findOrders
	
	if task = "deleteUnpaidOrders" then ' delete unpaid orders 60 days or older
		toolTopic = "Unpaid orders 60 days or older deleted"
		set rsDB2 = Server.CreateObject("ADODB.RecordSet")
		SQL = "SELECT orders.ID, orders.orderID, orders.dateAdded, account.firstName, account.lastName FROM orders LEFT JOIN account ON orders.ID = account.ID WHERE datePaid IS NULL AND orders.dateAdded < #" & dateSerial(year(date),month(date())-2,day(date())) & "# ORDER BY orders.dateAdded DESC"
		rsDB.open SQL, recordsConn,0,1
		if not rsDB.BOF and not rsDB.EOF then
			msgText = "These unpaid orders have been deleted <font color='#009900'>successfully</font>:<br>&nbsp;"
			while not rsDB.eof
				orderID = rsDB("orderID")' use to delete order from orderDetails table
				rsDB2.Open "DELETE FROM orderDetails WHERE orderID=" & orderID, recordsConn,0,1
				fullNameLink = rsDB("firstName") & " " & rsDB("lastName")
				if fullNameLink = " " then fullNameLink = "Unknown"
				
				msgText = msgText & "<br>Order# " & rsDB("orderID") & " from " & rsDB("dateAdded") & " for " & fullNameLink
				rsDB.movenext
			wend
			rsDB2.open "DELETE FROM orders WHERE datePaid IS NULL and dateAdded < #" & dateSerial(year(date),month(date())-2,day(date())) & "#", recordsConn,0,1
		end if
		rsDB.close
		set rsDB2 = nothing
	end if ' deleteUnpaidOrders
	
	if task = "find60dayOldAccounts" then ' display 60 day old accounts with no orders
		toolTopic = "60 day old accounts with no orders"
		noOrderCount = 0
		set rsDB2 = server.CreateObject("ADODB.RecordSet")
		SQL = "SELECT account.ID, account.dateAdded, account.firstName, account.lastName FROM account WHERE dateAdded < #" & dateSerial(year(date),month(date())-2,day(date())) & "# AND accountType=1 ORDER BY dateAdded DESC"
		rsDB.open SQL, recordsConn,0,1
		if not rsDB.BOF and not rsDB.EOF then' account table opened properly
			while not rsDB.eof
				ID = rsDB("ID")
				rsDB2.Open "SELECT orderID FROM orders WHERE ID=" & ID,recordsConn,0,1
				if rsDB2.BOF and rsDB2.EOF then' no order for the account found
					if noOrderCount = 0 then
						msgText = "These accounts are older than " & dateSerial(year(date),month(date())-2,day(date())) & " (60 days) and have no orders:<br>&nbsp;"
					end if
					fullNameLink = rsDB("firstName") & " " & rsDB("lastName")
					if fullNameLink = " " then
						fullNameLink = "Unknown"
						else
							fullNameLink = "<a href='accounts_edit.asp?ID=" & ID & "' class='linkMed'>" & fullNameLink & "</a>"
					end if
				'	Response.Write("<br><a href='accounts_edit.asp?ID=" & ID & "' class='linkMed'>Account# " & ID & "</a> opened " & rsDB("dateAdded") & " by " & fullNameLink & chr(10))
					msgText = msgText & "<br><a href='accounts_edit.asp?ID=" & ID & "' class='linkMed'>Account# " & ID & "</a> opened " & rsDB("dateAdded") & " by " & fullNameLink
					noOrderCount = noOrderCount + 1
				end if
				rsDB2.close
				rsDB.movenext
			wend
		end if
		
		if noOrderCount = 0 then 
			msgText = "There are no accounts older than 60 days with no orders.<br><font color='#990000'>No actions were taken.</font>"
			else
				msgText = msgText & "<p>&nbsp;</p><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:verify60dayOldAccountDelete();' class='linkMed'>Click here to delete these " & noOrderCount & " accounts permanently</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"
		end if
		rsDB.close
	end if ' find60dayOldAccounts
	
	if task = "delete60dayOldAccounts" then ' delete 60 day old accounts with no orders
		toolTopic = "60 day old accounts with no orders deleted"
		noOrderCount = 0
		set rsDB2 = server.CreateObject("ADODB.RecordSet")
		SQL = "SELECT account.ID, account.dateAdded, account.firstName, account.lastName, account.email, account.acceptOffers FROM account WHERE dateAdded < #" & dateSerial(year(date),month(date())-2,day(date())) & "# AND accountType=1 ORDER BY dateAdded DESC"
		rsDB.open SQL, recordsConn,0,1
		if not rsDB.BOF and not rsDB.EOF then ' account table opened properly
			while not rsDB.eof
				ID = rsDB("ID")
				rsDB2.Open "SELECT orders.orderID FROM orders WHERE ID=" & ID,recordsConn,0,1
				if rsDB2.BOF and rsDB2.EOF then ' no order for the account found
					if noOrderCount = 0 then
						msgText = "These accounts have been deleted <font color='#009900'>successfully</font>:<br>&nbsp;"
					end if
					fullNameLink = rsDB("firstName") & " " & rsDB("lastName")
					if fullNameLink = " " then fullNameLink = "Unknown"
					msgText = msgText & "<br>Account# " & ID & "</a> opened " & rsDB("dateAdded") & " by " & fullNameLink
					rsDB2.close
					
'					Save email address in mailingListEmails table
					email = rsDB("email")
					acceptOffers = rsDB("acceptOffers")
					rsDB2.Open "INSERT INTO mailingListEmails (email,mailingListCategory,acceptOffers) VALUES ('" & email & "',2," & acceptOffers & ")", recordsConn,1,3
			
					rsDB2.open "DELETE FROM account WHERE ID=" & ID,recordsConn,0,1
					rsDB2.open "DELETE FROM accountInfo WHERE ID=" & ID,recordsConn,0,1
'				
					noOrderCount = noOrderCount + 1
					else
						rsDB2.close
				end if
				rsDB.movenext
			wend
			
			else
				msgText = "There are no accounts older than 60 days with no orders.<br><font color='#990000'>No actions were taken.</font>"
		end if
		rsDB.close
		set rsDB2 = nothing
	end if ' delete60dayOldAccounts
	
	if task = "findZeroStockProducts" then ' display products with 0 quantity
		toolTopic = "Products with 0 quantity in stock"
		noOrderCount = 0
		
		SQL = "SELECT items.itemID, items.itemName FROM items WHERE itemStock=0 ORDER BY itemID"
		rsDB.open SQL, productsConn,0,1
		if not rsDB.BOF and not rsDB.EOF then
			msgText = "These products have a quantity of zero:<br>&nbsp;"
			while not rsDB.eof
				itemName = rsDB("itemName")
				if isNull(itemName) then
					productLink = "Unknown"
					else
						productLink = "<a href='products_edit.asp?itemID=" & rsDB("itemID") & "' class='linkMed'>" & itemName & "</a>"
				end if
			'	Response.Write("<br>ID # " & rsDB("itemID") & " : " & productLink )
				msgText = msgText & "<br>ID # " & rsDB("itemID") & " : " & productLink
				noOrderCount = noOrderCount + 1
				rsdb.movenext
			wend
		'	Response.Write("</td></tr>" & chr(10))
		'	Response.Write("<tr><td align='center' class='fontMed'><p>&nbsp;</p><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:verifyZeroStockProductsDelete();' class='linkMed'>Click here to delete these  " & noOrderCount & " products permanently</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'></td></tr>" & chr(10))
			msgText = msgText & "<p>&nbsp;</p><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:verifyZeroStockProductsDelete();' class='linkMed'>Click here to delete these " & noOrderCount & " products permanently</a>.&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"
			else ' no records
				msgText = "There are no products with a quantity of zero on file.<br><font color='#990000'>No actions were taken.</font>"
			'	Response.Write("<tr><td align='center' class='fontMed'><p>&nbsp;</p>There are no products with a quantity of zero on file.</td></tr>")
		end if
		rsDB.close
				
	end if ' findZeroStockProducts
	
	if task = "deleteZeroStockProducts" then ' delete products with 0 quantity
		toolTopic = "Products with 0 quantity in stock deleted"
		iCount = 0		
		set fs = CreateObject("Scripting.FileSystemObject")
		SQL = "SELECT items.itemID FROM items WHERE itemStock=0"
		rsDB.open SQL, productsConn,1,1
		pCount = rsDB.recordCount
		while not rsDB.eof ' remove images from server using itemID #

			call removeImage( server.MapPath("/" & application("cartImagesFolder") & "/image_" & rsDB("itemID") & ".jpg" ) )
			call removeImage( server.MapPath("/" & application("cartImagesFolder") & "/image_" & rsDB("itemID") & ".gif" ) )
					
			call removeImage( server.MapPath("/" & application("cartImagesFolder") & "/thumbnail_" & rsDB("itemID") & ".jpg" ) )
			call removeImage( server.MapPath("/" & application("cartImagesFolder") & "/thumbnail_" & rsDB("itemID") & ".gif" ) )
					
			rsDB.movenext
		wend
		rsDB.close
	
		rsDB.open "DELETE FROM items WHERE itemStock=0",productsConn,0,1
			
		set fs = nothing
		
		msgText = pCount & " products with a quantity of zero and " & iCount & " images have been deleted <font color='#009900'>successfully</font>:<br>&nbsp;"
	end if ' delete products with 0 quantity
	
	
	if task = "deleteInactiveAccounts" then ' delete account where activeRecord=false
'		findInactiveAccounts done account display page search and sort
		toolTopic = "In-active franchisee accounts deleted"
		
		delCount = 0
		fullName = ""
		adjText = null
'		Get accountType 1,2,3,4,5,6 records - Customer and Pro-form customer
	'	rsDB.Open "SELECT account.ID, account.accountType, account.firstName, account.lastName, account.email, account.acceptOffers FROM account WHERE activeRecord=false AND (accountType>2 AND accountType<9)", recordsConn,0,1
		rsDB.Open "SELECT account.ID, account.accountType, account.firstName, account.lastName, account.email, account.acceptOffers FROM account WHERE activeRecord=false", recordsConn,0,1
		if not rsDB.bof and not rsDB.eof then
			set rsDB2 = Server.CreateObject("ADODB.Recordset")
			
			while not rsDB.EOF ' find all orders by this customer and add a note to the adjText for the order before deleting account
				ID = rsDB("ID")
				fullName = rsDB("firstName") & " " & rsDB("lastName")
				if fullName = " " then fullName = "*Name not available*"

'				Find all orders by this user & update adjText to display a user deleted message
				rsDB2.Open "SELECT orders.adjText FROM orders WHERE ID=" & ID, recordsConn,1,3
				if not rsDB2.EOF then
					adjText = rsDB2("adjText")
					adjText = left("Account " & ID & ", " & fullName & " deleted " & date() & " : " & adjText,100)
					rsDB2("adjText") = adjText
					rsDB2.update
				end if
				rsDB2.close

'				Save email address in mailingListEmails table
				if not isNull(rsDB("email")) and rsDB("email") <> "" then rsDB2.Open "INSERT INTO mailingListEmails (email,mailingListCategory,acceptOffers) VALUES ('" & rsDB("email") & "'," & rsDB("accountType") & ", " & rsDB("acceptOffers") & ")", recordsConn,1,3
'				Do not add first and last name
				delCount = delCount + 1

				rsDB.movenext
			wend
			rsDB.Close

'			Cascade delete records from account and accountInfo tables
	'		rsDB.Open "DELETE FROM account WHERE activeRecord=false AND (accountType>2 AND accountType<9)", recordsConn, 0, 1
			rsDB.Open "DELETE FROM account WHERE activeRecord=false", recordsConn, 0, 1
			
			msgText = delCount & " in-active customer accounts have been deleted <font color='#009900'>successfully</font>.<br>&nbsp;"
			set rsDB2 = Nothing
			
			else
				rsDB.Close
				msgText = "No in-active customer accounts were found.<br><font color='#990000'>No actions were taken.</font>"
		end if
	end if ' deleteInactiveAccounts
	
	if task = "deleteCancelledOrders" then ' delete cancelled orders
		toolTopic = "Remove all cancelled orders"
		SQL = "SELECT orders.ID, orders.orderID, orders.dateAdded, account.firstName, account.lastName FROM orders LEFT JOIN account ON orders.ID = account.ID WHERE dateCancelled IS NOT NULL ORDER BY orders.dateAdded DESC"
		rsDB.open SQL, recordsConn,0,1
		if not rsDB.BOF and not rsDB.EOF then
			set rsDB2 = Server.CreateObject("ADODB.RecordSet")
			msgText = "These cancelled orders have been deleted <font color='#009900'>successfully</font>:<br>&nbsp;"
			while not rsDB.eof
				orderID = rsDB("orderID")' use to delete order from orderDetails table

'				Look up product ID to decrease the item tracking qtySold field
				itemID = 0
				rsDB2.Open "SELECT orderDetails.itemID, orderDetails.itemQuantity FROM orderDetails WHERE orderID=" & orderID, recordsConn,0,1
				if not rsDB2.bof and not rsDB.eof then ' record ID found
					itemID = rsDB2("itemID")
					if isNull(itemID) or itemID = "" then itemID = 0
					itemQuantity = rsDB2("itemQuantity")
					if isNull(itemQuantity) or itemQuantity = "" then itemQuantity = 0
					rsDB2.close
					
					rsDB2.open "UPDATE items SET qtySold=qtySold+" & itemQuantity & " WHERE itemID=" & itemID, productsConn,1,3
					else
						rsDB2.close
				end if

'				Delete orderDetails record permanently				
				rsDB2.Open "DELETE FROM orderDetails WHERE orderID=" & orderID, recordsConn,0,1
				fullNameLink = rsDB("firstName") & " " & rsDB("lastName")
				if fullNameLink = " " then fullNameLink = "Unknown"
		
				msgText = msgText & "<br>Order# " & rsDB("orderID") & " from " & rsDB("dateAdded") & " for " & fullNameLink
				rsDB.movenext
			wend
			rsDB2.open "DELETE FROM orders WHERE dateCancelled IS NOT NULL", recordsConn,0,1
			set rsDB2 = nothing
			else
				msgText = "No cancelled orders were found in the database.<br><font color='#990000'>No actions were taken.</font>"
		end if
		rsDB.close
	end if ' deleteCancelledOrders
	
	
	if task = "resizeImages" then ' resize all .jpg product images
'		Standard width and height of product images set at top of page
		toolTopic = ".jpg product image summary"
		folderPath = server.MapPath("/" & application("cartImagesFolder"))
	
		imageCount = 0 ' number of .jpg images on file
		lastItemID = 0 ' number of active items in the db
		SQL = "SELECT MAX(itemID) AS lastItemID FROM items WHERE activeRecord=true"
		rsDB.open SQL, productsConn,0,1
		if not rsDB.bof and not rsDB.eof then lastItemID = rsDB("lastItemID")
		rsDB.close
'		Response.Write("<br>lastItemID=" & lastItemID)
		
		if lastItemID > 0 then ' there are active items
			set fs = CreateObject("Scripting.FileSystemObject")

			for itemCount = 1 to lastItemID
				imageName = findImageName(server.MapPath("/" & application("cartImagesFolder") & "/image_" & itemCount),"image_" & itemCount) ' functions_extra
				if len(imageName) > 4 then
					if right(imageName,3) = "jpg" then imageCount = imageCount + 1
				end if
			next
			
			resizeCount = 0
			saveCount = 0
			badSaveCount = 0
			if Request.QueryString("apply") = "true" then ' do the resize
				toolTopic = "All .jpg product images re-sized"
	'			Server Objects AspImage component needed					
				set aspImage = Server.CreateObject("AspImage.Image")
				
				for itemCount = 1 to lastItemID
					imageName = findImageName(server.MapPath("/" & application("cartImagesFolder") & "/image_" & itemCount),"image_" & itemCount) ' functions_extra
					if right(imageName,3) = "jpg" then
						imagePath = folderPath & "/" & imageName
						if aspImage.loadimage( imagePath ) then ' Get image
							imageReSize = ""
							currentWidth = aspImage.maxX ' current image dims
							currentHeight = aspImage.maxY ' current image dims
							
							if currentWidth > imageX or currentHeight > imageY then ' resize image if height or width greater than allowable dims.
								widthRatio = imageX / currentWidth
								heightRatio = imageY / currentHeight
								if widthRatio < heightRatio then ' resize making the width the max dim.
									newImageX = imageX
									newImageY = int(currentHeight*widthRatio)
									else ' resize making the height the max dim.
										newImageX = int(currentWidth*heightRatio)
										newImageY = imageY
								end if
								aspImage.ResizeR newImageX,newImageY
								resizeCount = resizeCount + 1
						
								aspImage.filename = imagePath
								if fs.FileExists(imagePath) then fs.DeleteFile(imagePath)
										
								if aspImage.saveimage then
									reSizeOK = true
									saveCount = saveCount + 1
									msgText = msgText & "<br>Resized: " & imagePath
									else
										badSaveCount = badSaveCount + 1 ' image not saved properly
								end if
								
							end if ' resize image
						end if ' aspImage.loadimage( imagePath )
					end if ' right(imageName,3) = "jpg"
				next
				
				set aspImage = nothing
						
				msgText = msgText & "<br>&nbsp;<br>"
				msgText = msgText & "There are " & imageCount & " .jpg product images in the folder: " & folderPath & "."
				msgText = msgText & "<br>&nbsp;<br>New maximum width = " & imageX
				msgText = msgText & "<br>New maximum height = " & imageY
				msgText = msgText & "<br>&nbsp;<br>Images re-sized: " & resizeCount
				msgText = msgText & "<br>Images re-saved: " & saveCount
				msgText = msgText & "<br>Images not able to save: " & badSaveCount
				else ' display count and prompt to resize images
					msgText = msgText & "There are " & imageCount & " .jpg product images that can be resized in the folder: " & folderPath & "."
					msgText = msgText & "<br>&nbsp;<br>New maximum width = " & imageX
					msgText = msgText & "<br>New maximum height = " & imageY
					msgText = msgText & "<br>&nbsp;<br>The images will be enlarged proportionally.<br><strong>Images will not be stretched in one direction only or cropped</strong>."
					msgText = msgText & "<br><br><strong>Images will not be enlarged if under " & imageX & " X " & imageY & " pixels</strong>."
					msgText = msgText & "<br>&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='tools.asp?task=resizeImages&apply=true' class='linkMed'>Do the resize ( This can take some time )</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"

			end if ' apply = true
			set fs = nothing
		end if ' lastItemID > 0	
	end if ' resizeImages

	if task = "createThumbs" then ' create .jpg product thumbnail images
'		Standard width and height of product thumbnail images set at top of page
		toolTopic = "Thumbnail .jpg product image creation summary"
		folderPath = server.MapPath("/" & application("cartImagesFolder"))
		
		imageCount = 0 ' number of .jpg images on file
		lastItemID = 0 ' number of active items in the db
		SQL = "SELECT MAX(itemID) AS lastItemID FROM items WHERE activeRecord=true"
		rsDB.open SQL, productsConn,0,1
		if not rsDB.bof and not rsDB.eof then lastItemID = rsDB("lastItemID")
		rsDB.close
'		Response.Write("<br>lastItemID=" & lastItemID)
		
		if lastItemID > 0 then ' there are active items
			set fs = CreateObject("Scripting.FileSystemObject")

			for itemCount = 1 to lastItemID
				imageName = findImageName(server.MapPath("/" & application("cartImagesFolder") & "/image_" & itemCount),"image_" & itemCount) ' functions_extra
				if len(imageName) > 4 then
					if right(imageName,3) = "jpg" then imageCount = imageCount + 1
				end if
			next
		
			resizeCount = 0
			saveCount = 0
			badSaveCount = 0
			if Request.QueryString("apply") = "true" then ' do the resize
				toolTopic = "Thumbnail product images re-sized"
	'			Server Objects AspImage component needed					
				set aspImage = Server.CreateObject("AspImage.Image")
				
				for itemCount = 1 to lastItemID
					imageName = findImageName(server.MapPath("/" & application("cartImagesFolder") & "/image_" & itemCount),"image_" & itemCount) ' functions_extra
					if right(imageName,3) = "jpg" then
						thumbnailName = findImageName(server.MapPath("/" & application("cartImagesFolder") & "/thumbnail_" & itemCount),"thumbnail_" & itemCount) ' functions_extra
						imagePath = folderPath & "/" & imageName
						thumbnailPath = folderPath & "/" & thumbnailName
						if aspImage.loadimage( imagePath ) then ' Get image
							imageReSize = ""
							currentWidth = aspImage.maxX ' current image dims
							currentHeight = aspImage.maxY ' current image dims
							
							if currentWidth > thumbX or currentHeight > thumbY then ' resize thumbnail if height or width greater than allowable dims.
								widthRatio = thumbX / currentWidth
								heightRatio = thumbY / currentHeight
								if widthRatio < heightRatio then ' resize making the width the max dim.
									newThumbX = thumbX
									newThumbY = int(currentHeight*widthRatio)
									else ' resize making the height the max dim.
										newThumbX = int(currentWidth*heightRatio)
										newThumbY = thumbY
								end if
								aspImage.ResizeR newThumbX,newThumbY
								resizeCount = resizeCount + 1

								aspImage.filename = thumbnailPath
								if fs.FileExists(thumbnailPath) then fs.DeleteFile(thumbnailPath)
										
								if aspImage.saveimage then
									reSizeOK = true
									saveCount = saveCount + 1
									msgText = msgText & "<br>Created: " & thumbnailPath
									rsDB("thumbnailName") = thumbnailName
									rsDB.update
									else
										badSaveCount = badSaveCount + 1 ' image not saved properly
								end if

							end if ' resize thumbnail
						end if ' aspImage.loadimage( imagePath )
					end if ' right(imageName,3) = "jpg"
				next
				
				set aspImage = nothing
			
				msgText = msgText & "<br>&nbsp;<br>"
				msgText = msgText & "There are " & imageCount & " .jpg product images in the folder: " & folderPath & "."
				msgText = msgText & "<br>&nbsp;<br>Maximum thumbnail width = " & thumbX
				msgText = msgText & "<br>Maximum thumbnail height = " & thumbY
				msgText = msgText & "<br>&nbsp;<br>Thumbnails re-sized: " & resizeCount
				msgText = msgText & "<br>Thumbnails saved: " & saveCount
				msgText = msgText & "<br>Thumbnails not able to save: " & badSaveCount
				
				else' display count and prompt to resize imges
					msgText = msgText & "There are " & imageCount & " .jpg product images that can be used for thumbnails in the folder: " & folderPath & "."
					msgText = msgText & "<br>&nbsp;<br>Maximum thumbnail width = " & thumbX
					msgText = msgText & "<br>Maximum thumbnail height = " & thumbY
					msgText = msgText & "<br>&nbsp;<br>The thumbnail will be trimmed proportionally.<br><strong>Images will not be stretched in one direction only or cropped</strong>."
					msgText = msgText & "<br>&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='tools.asp?task=createThumbs&apply=true' class='linkMed'>Create thumbnails ( This can take some time )</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"
			end if ' apply = true
			set fs = nothing
		end if ' lastItemID > 0	
	end if ' createThumbs
	
	if task = "resizeThumbs" then ' resize all .jpg product thumbnail images
'		Standard width and height of product thumbnail images set at top of page
		toolTopic = "Re-size thumbnail .jpg product images"
		folderPath = server.MapPath("/" & application("cartImagesFolder"))
	
		imageCount = 0 ' number of .jpg images on file
		lastItemID = 0 ' number of active items in the db
		SQL = "SELECT MAX(itemID) AS lastItemID FROM items WHERE activeRecord=true"
		rsDB.open SQL, productsConn,0,1
		if not rsDB.bof and not rsDB.eof then lastItemID = rsDB("lastItemID")
		rsDB.close
'		Response.Write("<br>lastItemID=" & lastItemID)
		
		if lastItemID > 0 then ' there are active items
			set fs = CreateObject("Scripting.FileSystemObject")

			for itemCount = 1 to lastItemID
	'			imageName = findImageName(server.MapPath("/" & application("cartImagesFolder") & "/image_" & itemCount),"image_" & itemCount) ' functions_extra
				thumbnailName = findImageName(server.MapPath("/" & application("cartImagesFolder") & "/thumbnail_" & itemCount),"thumbnail_" & itemCount) ' functions_extra
				if len(thumbnailName) > 4 then
					if right(thumbnailName,3) = "jpg" then imageCount = imageCount + 1
				end if
			next
		
			resizeCount = 0
			saveCount = 0
			badSaveCount = 0
			if Request.QueryString("apply") = "true" then' do the resize
'				Server Objects AspImage component needed					
				set aspImage = Server.CreateObject("AspImage.Image")
				
				for itemCount = 1 to lastItemID
					thumbnailName = findImageName(server.MapPath("/" & application("cartImagesFolder") & "/thumbnail_" & itemCount),"thumbnail_" & itemCount) ' functions_extra
			'		imageName = findImageName(server.MapPath("/" & application("cartImagesFolder") & "/image_" & itemCount),"image_" & itemCount) ' functions_extra
					if right(thumbnailName,3) = "jpg" then
						imagePath = folderPath & "/" & thumbnailName
						if aspImage.loadimage( imagePath ) then ' Get image
							imageReSize = ""
							currentWidth = aspImage.maxX ' current image dim
							currentHeight = aspImage.maxY ' current image dim

							if currentWidth > thumbX or currentHeight > thumbY then ' resize thumbnail if height or width greater than allowable dims.
								widthRatio = thumbX / currentWidth
								heightRatio = thumbY / currentHeight
								if widthRatio < heightRatio then ' resize making the width the max dim.
									newThumbX = thumbX
									newThumbY = int(currentHeight*widthRatio)
									else ' resize making the height the max dim.
										newThumbX = int(currentWidth*heightRatio)
										newThumbY = thumbY
								end if
								aspImage.ResizeR newThumbX,newThumbY
								resizeCount = resizeCount + 1

								aspImage.filename = imagePath
								if fs.FileExists(imagePath) then fs.DeleteFile(imagePath)
	
								if aspImage.saveimage then
									reSizeOK = true
									saveCount = saveCount + 1
									Response.Write("<br>Updated: " & imagePath)
									else
										badSaveCount = badSaveCount + 1 ' image not saved properly
								end if

							end if ' resize thumbnail
						end if ' aspImage.loadimage( imagePath )
					end if ' right(thumbnailName,3) = "jpg"
				next
				Response.Write("</td></tr>")
				
				set aspImage = nothing
				
				msgText = msgText & "<br>&nbsp;<br>"
				msgText = msgText & "There are " & imageCount & " .jpg product thumbnail images in the folder: " & folderPath & "."
				msgText = msgText & "<br>&nbsp;<br>New maximum width = " & thumbX
				msgText = msgText & "<br>New maximum height = " & thumbY
				msgText = msgText & "<br>&nbsp;<br>Images re-sized: " & resizeCount
				msgText = msgText & "<br>Images re-saved: " & saveCount
				msgText = msgText & "<br>Images not able to save: " & badSaveCount
				else ' display count and prompt to resize images
					msgText = msgText & "There are " & imageCount & " .jpg product thumbnail images that can be resized in the folder: " & folderPath & "."
					msgText = msgText & "<br>&nbsp;<br>New maximum width = " & thumbX
					msgText = msgText & "<br>New maximum height = " & thumbY
					msgText = msgText & "<br>&nbsp;<br>The thumbnail images will be enlarged proportionally.<br><strong>Images will not be stretched in one direction only or cropped</strong>."
					msgText = msgText & "<br><br><strong>Thumbnail images will not be enlarged if under " & thumbX & " X " & thumbY & " pixels</strong>."
					msgText = msgText & "<br>&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='tools.asp?task=resizeImages&apply=true' class='linkMed'>Do the resize ( This can take some time )</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"

			end if ' apply = true
			set fs = nothing
		end if ' lastItemID > 0	
	end if ' resizeThumbs

	colSpan = 2
	tableWidth = 600
%>

<div align='center'><center>
<table class='tableStyle1a' width='<%=tableWidth%>' cellpadding='0' cellspacing='0'>
  <tr class='heading1'>
	<td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td align='left' height='26'><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="fontMed" width="<%=tableWidth%>" border="0" cellpadding="0" cellspacing="0">
<%
	if msgText <> "" then msgText = msgText & "<br>&nbsp;"
	call displayMsg(msgText) ' ../ssi/functions_extras.asp
%>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td><!--  -->
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>

<%
	if session("adminAccess") then
%>
		<tr class="heading2">
			<td colspan="<%=colSpan%>" height="22">ASI Tools</td>
		</tr>
		<tr>
			<td height="22" colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="tools_export.asp" class="linkMed">Export instrument data to a raw data file (Can be used by SPSS)</a></td>
		</tr>
		<tr>
			<td height="22" colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="tools_merge.asp" class="linkMed">Create mail merge file for mailing labels</a></td>
		</tr>
		<tr>
			<td height="22" colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="tools_recalc.asp?task=recalc" class="linkMed">Recalculate group log counts (Male, female and unknown)</a></td>
		</tr>
		<tr>
			<td height="22"></td>
			<td colspan='<%=colSpan-1%>' class='fontSmall'>This fuction is set as a Scheduled Task and is automatically performed each morning at 2:00 am Mountain Time. (http://assess.connectiveleadership.com/admin/tools_recalc.asp?task=all)</td>
		</tr>
		<tr>
			<td height="22" colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="tools_transfer.asp?task=enter" class="linkMed">Data transfer tools</a></td>
		</tr>
		<tr>
			<td height="22" colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="tools_soc_convert.asp?task=SOC" class="linkMed">Convert SOC codes</a></td>
		</tr>
		<tr>
			<td height="22" colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="tools_naics_convert.asp" class="linkMed">Convert NAICS codes</a></td>
		</tr>
<%	end if	%>


<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" border="0" cellpadding="0" cellspacing="0">
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td><!--  -->
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>
  <tr class="heading2">
	<td colspan="<%=colSpan%>" height="22">Product Tools</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="tools.asp?task=productList" class="linkMed">Display all products and prices as a printable list</a></td>
  </tr>
<%
	if session("adminAccess") then
%>
		<tr>
			<td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="products.asp?search=yes&amp;searchField=zeroStockProducts&amp;searchText=" class="linkMed">View all products with a stock quantity of zero in the database</a></td>
		</tr>
<%
	end if
%>
  <tr>
    <td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="reports.asp?task=qtySold" class="linkMed">Re-calculate all product quantity sold values</a>&nbsp;<small>(This can take two to four minutes, please be patient)</td>
  </tr>

<%
	if session("webMasterAccess") then
%>	
		<tr>
			<td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="tools.asp?task=resizeImages" class="linkMed">Resize .jpg product images. (<%=imageX%> width X <%=imageY%> height max.)</a></td>
		</tr>
		<tr>
			<td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="tools.asp?task=createThumbs" class="linkMed">Create thumbnail images (<%=thumbX%> X <%=thumbY%>) from .jpg product images</a></td>
		</tr>
		<tr>
			<td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="tools.asp?task=resizeThumbs" class="linkMed">Resize .jpg thumbnail images. (<%=thumbX%> width X <%=thumbY%> height max.)</a></td>
		</tr>
		
<%
	end if
%>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth+4%>" border="0" cellpadding="0" cellspacing="0">
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td><!--  -->
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>
  <tr class="heading2">
	<td colspan="<%=colSpan%>" height="22">Account Tools</td>
  </tr>
<%
	if session("adminAccess") then
%>
		<tr>
			<td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="tools.asp?task=find60dayOldAccounts" class="linkMed">Find 60 day old accounts with no orders and batch delete if needed</a></td>
		</tr>	
		<tr>
			<td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="customers.asp?search=yes&amp;searchField=oldAccountsNoOrders&amp;searchText=" class="linkMed">View all 60 day old accounts with no orders</a></td>
		</tr>
<%
	end if

	if session("webMasterAccess") then
%>	
		<tr>
			<td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="customers.asp?search=yes&amp;searchField=inActiveRecord&amp;searchText=" class="linkMed">View all in-active accounts</a>&nbsp;&nbsp;&nbsp;<img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="javascript:verifyInactiveAccountDelete();" class="linkMed">Delete all in-active accounts</a></td>
		</tr>
<%
	end if
%>
  
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth+4%>" border="0" cellpadding="0" cellspacing="0">
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td><!--  -->
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>
  <tr class="heading2">
	<td colspan="<%=colSpan%>" height="22">Order Tools</td>
  </tr>
<%
	if session("adminAccess") then
%>
		<tr>
			<td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="tools.asp?task=findOrders" class="linkMed">Find unpaid orders 60 days or older and batch delete if needed</a></td>
		</tr>
<%
	end if
%>
  <tr>
	<td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="orders.asp?search=yes&amp;searchField=oldUnpaidOrders&amp;searchText=" class="linkMed">View all unpaid orders 60 days or older</a></td>
  </tr>
<%
	if session("webMasterAccess") then
%>	
		<tr>
			<td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="orders.asp?search=yes&amp;searchField=allCancelledOrders&amp;searchText=" class="linkMed">View all cancelled orders</a>&nbsp;&nbsp;&nbsp;<img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="javascript:verifyCancelledOrdersDelete();" class="linkMed">Delete all cancelled orders</a></td>
		</tr>
<%
	end if
%>

  <tr>
	<td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="http://www.ups.com/WebTracking/track?loc=en_US" class="linkMed">Track an order shipped by UPS.</a></td>
  </tr>
  
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth+4%>" border="0" cellpadding="0" cellspacing="0">
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td><!--  -->
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>
  <tr class="heading2">
	<td colspan="<%=colSpan%>" height="22">Miscellaneous Tools</td>
  </tr>
<%
		if session("webMasterAccess") then
%>
		  <tr>
			<td height="22" colspan="<%=colSpan%>"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="tools_sqledit.asp" class="linkMed">Sql Editor</a></td>
		  </tr>
		  <tr>
			<td height="22" colspan="<%=colSpan%>"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="tools_db.asp" class="linkMed">Database Tools</a></td>
		  </tr>
<%
		end if
%>
  <tr>
	<td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="tools_static.asp" class="linkMed">File system based static file tools</a></td>
  </tr>
  <tr>
	<td height="22" colspan="<%=colSpan%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="javascript:verifyReset();" class="linkMed">Reset session variables</a></td>
  </tr>
</table>
</center></div>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
