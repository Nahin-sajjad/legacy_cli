<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	menuName = "cart"
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_products.asp'-->

<!--#include virtual="/ssi/functions_formatting.asp"-->

<!--#include virtual='/ssi/functions_accounts.asp'-->
<!-- checkForDiscount -->
<%
'	+++++	Define page vars
	extraWidth = 10
	tableWidth = 680 - extraWidth
	colSpan = 6
	
	pageTitle = "Shopping cart"
	if not session("memberAccess") and not session("passAccess") then Response.Redirect("account_login.asp?task=logout")
	
	Set rsDB = Server.CreateObject("ADODB.Recordset")
	Set rsDB2 = Server.CreateObject("ADODB.Recordset") ' used for 'People also bought'
	
	noCart = true
	shippingBaseRate = 7.50 ' default
	shipWeightMultiplier = 1 ' default
	
'	Get current shippingBaseRate and shipWeightMultiplier
	rsDB.Open "SELECT shipping.shippingBaseRate, shipping.shipWeightMultiplier FROM shipping WHERE shipMethodID=2", recordsConn,0,1 ' 2=ups ground
	if rsDB.bof and rsDB.EOF then ' no record found
		rsDB.Close
		set rsDB = nothing
		Response.Redirect("../" & application("cartFolder") & "/cart_error.asp?eCode=1&data=" & shipMethodID)
		else
			shippingBaseRate = checkNull(rsDB("shippingBaseRate"),"num")
			shipWeightMultiplier = checkNull(rsDB("shipWeightMultiplier"),"num")
	end if
	rsDB.Close
	if isNull(shippingBaseRate) then shippingBaseRate = 7.5
	if isNull(shipWeightMultiplier) then shipWeightMultiplier = 1
		
'	call getShippingInfo(840,2) ' functions_accounts ' 840=USA, 2=ups ground default
	
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="javascript">
<!--

	function checkRemove (url,item) {
		if ( confirm("Are you sure? Click 'OK' to remove the " + item +" from your cart.") ) {
			location.href = url
			}
			return;
		}
	
	var continue_shop_hover = new Image();continue_shop_hover.src = "images/cart/cart_continue_shop_hover.gif";
	var check_out_hover = new Image();check_out_hover.src = "images/cart/cart_check_out_hover.gif";
	
//-->
</script>

<link rel="stylesheet" type="text/css" href="../styles.css">

<style>
	.qtyField { background-color: #eeeeee; font-family: verdana, arial, helvetica; font-size: 11px; height: 16px; width: 30px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body>

<!--#include virtual='/ssi/banner_cprc.asp'-->

<div align="center"><center>
<table class="tableStyle1m" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td height="26"><%=pageTitle%></td>
  </tr>
</table>
</center></div>

<%
'		+++++	Check for shipping discount
'		shipDisplayDiscount = false
'		shipDiscountPercent = 0
'		shipDiscountName = ""
'		colorCode = "000000"
'		shipDiscountThreshold = 0
'		activeRetail = false
'		activePro = false
'		activeInternational = false
'		shippingDiscountHtml = getShippingDiscountText() ' ../ssi/functions_accounts

'		+++++	Check for site-wide sale
'		displayDiscount = false
'		discountPercent = 0
'		discountName = ""
'		colorCode = "000000"
'		discountDesc = ""
'		discountHtml = getDiscountText() '  ../ssi/functions_accounts

		block1Msg = ""
'		msgTableWidth = tableWidth + extraWidth
'		if shippingDiscountHtml <> "" then block1Msg = block1Msg & shippingDiscountHtml
'		if discountHtml <> "" then block1Msg = block1Msg & discountHtml
		
'		Site-wide sale or shipping discount message
'		block1Msg = "test message"
'		if block1Msg <> "" then ' add sale information
'			discountBlockMsg = discountBlockMsg & "<table class='tableStyle2m' align='center' cellpadding='0' cellspacing='0' width='" & msgTableWidth & "'>" & chr(10)
'			discountBlockMsg = discountBlockMsg & block1Msg & chr(10)
'			discountBlockMsg = discountBlockMsg & "</table>" & chr(10)
'		end if
'		Response.Write(discountBlockMsg)

	if Session("cartItem") > 0 then
%>
	<div align="center"><center>
	<table class="tableStyle2m" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
	  <tr>
		<td colspan="2" width="<%=tableWidth-226%>"><img src='../images/spacer.gif' width="<%=tableWidth-226%>" height="1"></td>
		<td width='70'><img src='../images/spacer.gif' width="70" height="1"></td>
		<td width='35'><img src='../images/spacer.gif' width="35" height="1"></td>
		<td width='70'><img src='../images/spacer.gif' width="70" height="1"></td>
		<td width='50'><img src='../images/spacer.gif' width="50" height="1"></td>
	  </tr>
	  <tr class="tableHeading2">
		<td height="16" colspan="2">&nbsp;Item number &amp; description</td>
		<td align="right">Price&nbsp;</td>
		<td align="center">Qty.</td>
		<td align="right">&nbsp;</td>
		<td>&nbsp;</td>
	  </tr>
	  <tr>
		<td valign="top" colspan="<%=colSpan%>"></td>
	  </tr>
  
	  <form method="post" name="updateQuantity" action="cart_item_add.asp?task=updateQuantity">

<%
	'	SQL1 = "SELECT items.proPrice, items.itemID, items.itemNum, items.itemName, items.itemRetailPrice, items.clearanceItem, items.clearancePrice, items.shipCost, items.itemWeight FROM items"	
		SQL1 = "SELECT items.itemID, items.itemNum, items.itemName, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.itemPrice6, items.clearancePrice, items.clearanceItem, items.shipCost, items.itemWeight FROM items "
		hrHtml = "<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-4 & "' height='2'></td></tr>"
		spacerHtml = "<tr><td colspan='" & colSpan & "'><img src='../images/spacer.gif' width='10' height='10'></td></tr>"
		Response.Write( hrHtml )
		
		alsoBought = ""
		otherItems = false ' set to true if other items people bought should display
		
		subTotal = 0
		rowFormat = "tableFont"
		totalWeightGrams = 0
		for counter = 1 to Session("cartItem") ' # of items in the cart
			itemID = Session("itemID" & counter )
			itemQ = Session("itemQ" & counter )
			
			if itemID <> "" then
				rsDB.Open SQL1 & " WHERE items.itemID=" & itemID, productsConn,0,1
				if not rsDB.BOF and not rsDB.EOF then
					itemID = rsDB("itemID")
					itemNum = rsDB("itemNum")
					itemName = rsDB("itemName")
					if rsDB("clearanceItem") then
					'	itemName = rsDB("itemName") & " (clearance)"
						itemName = rsDB("itemName") & " (On sale)"
				'		if session("proForm") and rsDB("proPrice") < rsDB("clearancePrice") then itemName = rsDB("itemName")
					end if
					
					itemWeight = rsDB("itemWeight")' grams
					if not isNumeric(itemWeight) then itemWeight = 0
					totalWeightGrams = totalWeightGrams + (itemWeight * itemQ)
					
					itemLink = "<a href='cart_item_review.asp?itemID=" & itemID & "&cartIndex=" & counter & "&qty=" & itemQ & "' class='tableLink'>" & itemName & "</a>"
					itemNumLink = "<a href='cart_item_review.asp?itemID=" & itemID & "&cartIndex=" & counter & "&qty=" & itemQ & "' class='tableLink'>" & itemNum & "</a>"
					 
'					get item price
			'		lineitemPrice = getPrice(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))' ../ssi/functions_products.asp 
			'		priceToDisplay = getPriceText(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))' ../ssi/functions_products.asp
					orderTypes(1,0) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
					orderTypes(1,1) = currencyTest(rsDB("itemRetailPrice")) ' functions_record_display
					orderTypes(1,2) = currencyTest(rsDB("itemPrice2")) ' functions_record_display
					orderTypes(1,3) = currencyTest(rsDB("itemPrice3")) ' functions_record_display
					orderTypes(1,4) = currencyTest(rsDB("itemPrice4")) ' functions_record_display
					orderTypes(1,5) = currencyTest(rsDB("itemPrice5")) ' functions_record_display
					orderTypes(1,6) = currencyTest(rsDB("itemPrice6")) ' functions_record_display
					orderTypes(1,7) = orderTypes(1,1)
						
					lineitemPrice = 0
					if isNumeric(orderTypes(1,session("orderTypeID"))) then lineitemPrice = cDbl(orderTypes(1,session("orderTypeID")))
					priceToDisplay = currencyTest(lineitemPrice)'getPriceText(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))' ../ssi/functions_products.asp
					
					lineItemTotal = lineitemPrice * Int(itemQ)
					subTotal = subTotal + lineItemTotal

					Response.Write("<tr class='" & rowFormat & "'>")
			'		Response.Write("<td>" & itemNumLink & "</td>" & chr(10))
			'		Response.Write("<td>" & itemLink & "</td>" & chr(10))
					Response.Write("<td colspan='2' valign='top'><b>" & itemNumLink & "</b>&nbsp;&nbsp;")
					Response.Write(itemLink & "</td>" & chr(10))
					Response.Write("<td align='right' valign='top'>" & priceToDisplay & "&nbsp;</td>" & chr(10))
					Response.Write("<td align='center' valign='top'><input type='text' class='qtyField' name='item" & counter & "Quantity' value='" & itemQ & "' maxlength='" & len(cStr(application("cartSize"))) & "'></td>" & chr(10))
					Response.Write("<td align='right' valign='top'>" & currencyTest(lineItemTotal) & "&nbsp;</td>" & chr(10))
					Response.Write("<td align='center' valign='top'><a href=""javascript:checkRemove('cart_item_remove.asp?cartIndex=" & counter & "','" & Replace(Replace(itemName,chr(34),"-"),chr(39),"-") & "')"" class='linkSmall'>Remove<br>item</a></td>" & chr(10))
					Response.Write("</tr>" & chr(10))
									
					if rowFormat = "tableFont" then
						rowFormat = "tableFont2"
						else
							rowFormat = "tableFont"
					end if
				end if ' not rsDB.BOF and not rsDB.EOF then
				rsDB.Close
				
'				+++++	People also bought system
				orderFound = false ' system removed
'				+++++	People also bought system end 
			end if
		next
	
		subTotal = round(subTotal,2)
		taxableTotal = subTotal
		
		Response.Write( hrHtml )

'		display Merchandise total (subTotal) and site-wide sale discount if any
		if discountPercent <> 0 then ' set by getDiscountText() '  ../ssi/functions_accounts
'			update taxableTotal
			taxableTotal = subTotal - round((subTotal * discountPercent),2)
		
			Response.Write("<tr class='tableFont'><td height='16' colspan='" & colSpan-2 & "' align='right'>Merchandise total:&nbsp;</td>")
			Response.Write("<td align='right'>" & currencyTest(subTotal) & "&nbsp;</td>")
			Response.Write("<td>&nbsp;</td></tr>" & chr(10))

			Response.Write("<tr class='tableFont'><td height='16' colspan='" & colSpan-2 & "' align='right'>" & discountName & " %" & (discountPercent * 100) & " discount:&nbsp;</td>")
			Response.Write("<td align='right'>-&nbsp;" & currencyTest(round(subTotal * discountPercent,2)) & "&nbsp;</td")
			Response.Write("><td>&nbsp;</td></tr>" & chr(10))
		
			Response.Write( hrHtml )
		end if

'		+++++	Display taxable (item) total ( subTotal - (subTotal * discountPercent))
		Response.Write("<tr class='tableFont'><td height='16' colspan='" & colSpan-4 & "'>&nbsp;</td>" & chr(10))
		Response.Write("<td colspan='2' align='right'>Item<!--Taxable--> total:&nbsp;</td>")
		Response.Write("<td align='right'>" & currencyTest(taxableTotal) & "&nbsp;</td>")
		Response.Write("<td>&nbsp;</td></tr>" & chr(10))

'		+++++	Estimated shipping
		totalWeightPounds = round(totalWeightGrams/448,0)
		if totalWeightPounds < 1 then totalWeightPounds = 1
		shipCostTotal = round(shippingBaseRate+(shipWeightMultiplier*totalWeightPounds),2)
		
'		applyShipDiscount = false ' check for shipping discount
'		if subTotal => shipDiscountThreshold and shipDiscountPercent > 0 then applyShipDiscount = true ' discount applies
'		if not activeRetail then applyShipDiscount = false
		
'		+++++	Does a shipping discount apply?
'		if applyShipDiscount then
'			if shipDiscountPercent = 1 then
'				shipCostTotal = 0
'				shipMethodHtml = "Free shipping " & totalWeightPounds & " lbs. by UPS ground"
'				else
'					shipCostTotal = shipCostTotal * shipDiscountPercent
'					shipMethodHtml = "Estimated shipping " & totalWeightPounds & " lbs. by UPS ground (%" & shipDiscountPercent*100 & " off)"
'			end if
'			else ' no shipping discount
				shipMethodHtml = "Estimated shipping " & totalWeightPounds & " lbs. by UPS ground"
'		end if

'		
		if session("shipMethodID") = 12 then ' Digital medium
			shipMethodHtml = "No shipping charges"
			shipCostTotal = 0
		end if
		
		Response.Write("<tr class='tableFont'><td height='16' colspan='" & colSpan-2 & "' align='right'>" & shipMethodHtml & ":&nbsp;</td>")
		Response.Write("<td align='right'>" & currencyTest(shipCostTotal) & "&nbsp;</td>")
		Response.Write("<td>&nbsp;</td></tr>")

'		+++++	Estimated total
		Response.Write("<tr class='tableHeading2'><td height='16' colspan='" & colSpan-2 & "' align='right'>* Estimated total:&nbsp;</td>")
		Response.Write("<td align='right'>" & currencyTest(taxableTotal+shipCostTotal) & "&nbsp;</td>")
		Response.Write("<td>&nbsp;</td></tr>")
'		Response.Write( spacerHtml )

'		+++++	State tax info	
'		Response.Write("<tr><td height='16' colspan='" & colSpan & "'><font class='fontSmall'>* " & application("salesTax") & "% tax for " & application("salesTaxState") & " residents will be calculated during checkout.</font></td></tr>")

'		+++++	Re-calculate link
		Response.Write("<tr><td height='16' colspan='" & colSpan & "' align='right'><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:document.updateQuantity.submit();' class='linkMed'><b>Recalculate the cart if you have changed any quantities</b></a></td></tr>")
	'	Response.Write("<tr><td height='16' colspan='" & colSpan & "' align='right'><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='cart_order_rfq.asp' class='linkSmall'>Create a 'Request For Quote'</a></td></tr>")
		Response.Write( spacerHtml )
		
		if not isNull(subTotal) then subTotal = cDbl(subTotal)
		if not isNull(application("orderMinimum")) then application("orderMinimum") = cDbl(application("orderMinimum"))

'		+++++	Minimum order amount check		
'		if subTotal < application("orderMinimum") then
'			Response.Write("  <tr>" & chr(10))
'			Response.Write("	<td colspan='" & colSpan-1 & "' align='center'><font color='#990000'><b>** Please note we require a " & currencyTest(application("orderMinimum")) & " minimum on all orders. **</b><br>&nbsp;</td>" & chr(10))
'			Response.Write("  <td></td></tr>" & chr(10))
'		end if
		
'		+++++	Minimum Intl. order amount check		
'		if Request.QueryString("m") = "1" then
'			Response.Write("  <tr>" & chr(10))
'			Response.Write("	<td colspan='" & colSpan-1 & "' align='center'><font color='#990000'><b>** Please note we require a " & currencyTest("150") & " USD minimum on all International orders. **</b><br>&nbsp;</td>" & chr(10))
'			Response.Write("  <td></td></tr>" & chr(10))
'		end if
		
'		+++++	People also bought....
	'	if otherItems then
	'		Response.Write("  <tr class='tableHeading2'><td height='16' colspan='" & colSpan & "'>&nbsp;People who bought the items you selected also bought:&nbsp;</td>")
	'		Response.Write("  </tr>")
	'
	'		Response.Write("  <tr class='tableFont'><td height='16' colspan='" & colSpan & "'>" & alsoBought & "</td>")
	'		Response.Write("  </tr>")
	'	end if
		
		set rsDB = Nothing
	
%>
		<tr>
		  <td colspan="<%=colSpan%>"><p align="center">&nbsp;<br><!--<a href="products_display.asp?showLast=true" onMouseOver="continue_shop.src=continue_shop_hover.src" onMouseOut="continue_shop.src='images/cart/cart_continue_shop.gif'"><img name="continue_shop" src="images/cart/cart_continue_shop.gif" border="0" width="170" height="20"></a>&nbsp;&nbsp;&nbsp;&nbsp;--><a href="account_login.asp" onMouseOver="check_out.src=check_out_hover.src" onMouseOut="check_out.src='images/cart/cart_check_out.gif'"><img name="check_out" src="images/cart/cart_check_out.gif" border="0" alt="Pay for the items in your cart" WIDTH="170" HEIGHT="20"></a></p></td>
		</tr>
	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>
<%
		else ' the cart is empty
			colspan = 3
%>

			<div align="center"><center>
			<table class="tableStyle2m" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
			  <tr>
				<td width="150"><img src='../images/spacer.gif' width="150" height="1"></td>
				<td width="<%=tableWidth-150-150%>"><img src='../images/spacer.gif' width="<%=tableWidth-150-150%>" height="1"></td>
				<td width="150"><img src='../images/spacer.gif' width="150" height="1"></td>
			  </tr>

			  <tr>
				<td align="center"><img class="imageStyle1" src="../images/spacer.gif" WIDTH="100" HEIGHT="157"></td>
				<td colspan="<%=colSpan-2%>" align="center">
				&nbsp;<br><b>There are no items in your cart<b><br>&nbsp;
				<!--&nbsp;<br><a href='../pages/fax_order_info.asp' class='linkMed'><b>Fax us an order<b></a><br>&nbsp;
				--><br>&nbsp;
				<br>&nbsp;&nbsp;<br><!--<a href="products_display.asp?showLast=true" onMouseOver="continue_shop.src=continue_shop_hover.src" onMouseOut="continue_shop.src='images/cart/cart_continue_shop.gif'"><img name="continue_shop" src="images/cart/cart_continue_shop.gif" border="0" width="170" height="20"></a>-->
				<br>&nbsp;</td>
				<td align="center"><img class="imageStyle1" src="../images/spacer.gif" WIDTH="100" HEIGHT="157"></td>
			  </tr>
<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>

<%
	end if ' Session("cartItem") >0

%>

</form>

<!--#include virtual='/ssi/footer.asp'-->

<img src='../images/spacer.gif' width="1" height="400">

</body>
</html>
