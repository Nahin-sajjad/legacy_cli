<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	menuName = "cart"
	
'	Clear member session vars
'	session vars will also clear the first time the customer goes to the secure (SSL) page (https://)
'	Customer account system vars
	session("memberID") = 0 ' access for accounts table records
	session("memberAccess") = false
	session("memberName") = ""
	session("accountType") = 0
	session("orderTypeID") = 0
		
'	Clear Shopping cart vars
	session("cartItem") = 0 ' how many items in the cart
	for c = 1 to application("maxQty")
		session("itemID" & c ) = ""
		session("itemNum" & c ) = ""
		session("itemName" & c ) = ""
		session("itemQ" & c ) = 0
		session("itemPrice" & c ) = 0
	next
	
'	Clear Customer order system vars from shipping_edit screen used by the invoice systems
	session("shipMethodID") = 2 ' ups ground default
	session("poNum") = ""
	session("comments") = "" ' order comments
	
'	session("orderID") = ""
	session("orderSaved") = false ' reset to allow another order ' cart_order_save.asp sets
%>


<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!-- ../ssi/functions_accounts.asp called in cart_invoice , dim orderTypes(), getShipCountry() -->

<%
'	+++++	Define page vars
	extraWidth = 12
	tableWidth = 680 - extraWidth
	colSpan = 2
	
	pageTitle = "Order confirmation" ' gets reset by cart_invoice
	checkOutStep = 6

	orderUpdated = checkNull(Request.form("orderUpdated"),"t/f")
	addressOK = checkNull(Request.form("addressOK"),"t/f")
	emailSent = checkNull(Request.form("emailSent"),"t/f")

	payMethodID = Request.form("payMethodID")
	select case payMethodID
		case "1" 'check or Money order
			paymentFormMethod = "Your"
			specialText = "<font color='#990000'>This order will be shipped when your payment is received.</font><br>&nbsp;<br>"
		case "2" ' paypal
			paymentFormMethod = "Your PayPal payment for"
		case "3" ' cc
			paymentFormMethod = "Your online credit card payment for"
'		case "4" ' Cash not allowed to web customers
'		case "5" ' Other not allowed to web customers
		case "6" ' Request for quote
			paymentFormMethod = "No payment is required and"
			specialText = "<font color='#000000'>This Request For Quote will be handled as soon as possible.</font><br>&nbsp;<br>"
		
		case else ' N/A
			payMethodID = 0
			paymentFormMethod = "Your (payment method unknown)"
	end select
		
	orderID = Request.form("orderID")
	if isNumeric(orderID) and orderID <> "" then
'		Response.Write("<br>orderID=" & orderID )

'		Reset account access vars
		session("memberID") = getAccountID(orderID) ' functions_accounts - used in cart_invoice
'		Response.Write("<br>session(memberID)=" & session("memberID") )
		session("memberAccess") = true
		session("memberName") = getMemberName(session("memberID")) ' functions_accounts
		session("accountType") = getAccountType(session("memberID")) ' functions_accounts
		session("proForm") = false
		if session("accountType") = 4 or session("accountType") = 6 or session("accountType") = 8 then session("proForm") = true
		
'		Set invoiceHtml variable
		ID = session("memberID")
'		shipMethodID passed in from parent page
'		poNum passed in from parent page
'		comments

		invoiceTableWidth = tableWidth

%>		<!--#include virtual="/ssi/cart_invoice.asp"--><%' sets rsDB object and nothings object
		singleEmail = email
				
		else ' error
			orderUpdated = false
			specialText = "The orderID (#" & orderID & ") returned to the cart_order_confirm.asp page is not valid."
	end if

	if orderUpdated then
		orderUpdatedText = "<img src='../images/system/icon_check.gif'>&nbsp;" & paymentFormMethod & " order #" & orderID & " has been recorded <font color='#009900'>successfully</font>.<br>&nbsp;"
		else
			orderUpdatedText = "<img src='../images/system/icon_ex.gif'>&nbsp;The payment date and payment method have not been recorded<br>but <b>order #" & orderID & " has been saved in the database.<br>&nbsp;"
	end if
	

	if addressOK then
		addressOKText = ""
		else
			addressOKText = "<img src='../images/system/icon_ex.gif'>&nbsp;No valid email address was entered.<br><font color='#990000'>No confirmation email was sent</font>.<br>&nbsp;"
	end if
	
	if emailSent then
		emailSentText = "<img src='../images/system/icon_check.gif'>&nbsp;A copy of order #" & orderID & " has been emailed<br>to " & singleEmail & " <font color='#009900'>successfully</font>.<br>&nbsp;"
		else
			emailSentText = "<img src='../images/system/icon_ex.gif'>&nbsp;A copy of the order could not be emailed<br>to " & session("memberName") & ".</font><br>There is a <font color='#990000'>problem with email server</font>.<br>&nbsp;"
	end if
	
'	add rfq test??? orderUpdatedText = ""
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" type="text/css" href="../styles.css">

</head>

<body>

<!--#include virtual='/ssi/banner_cprc.asp'-->

<div align="center"><center>
<table class="tableStyle1m" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td height='26'><%=pageTitle%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2m" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
  <tr>
    <td align='center'><%=orderUpdatedText%></td>
  </tr>
   <tr>
    <td align='center'><%=addressOKText%></td>
  </tr>
   <tr>
    <td align='center'><%=emailSentText%></td>
  </tr>
  <tr>
    <td align='center'><%=specialText%></td>
  </tr>
  <tr>
    <td align='center'><%=invoiceHtml%></td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

<img src='../images/spacer.gif' width='1' height='400'>

</body>
</html>
