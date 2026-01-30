<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	menuName = "cart"
	
	if Session("cartItem") = 0 then Response.Redirect("cart_display.asp") ' no items in cart

	ID = session("memberID")
	if isNull(ID) or ID = "" or not isNumeric(ID) then Response.Redirect("cart_error.asp?eCode=9&data=" & ID)
	if ID = 0 then Response.Redirect("account_login.asp")

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!-- ../ssi/functions_accounts.asp called in cart_invoice , dim orderTypes(), getShipCountry() -->
<!--#include virtual='/ssi/functions_formatting.asp'-->
<%
	
'	+++++	Define page vars
	extraWidth = 12
	tableWidth = 680 - extraWidth
	colSpan = 3
	
	invoiceTableWidth = tableWidth
	
	pageTitle = ""
	
	pageTitle = "Order review"
	checkOutStep = 4
		
	adjAmount = 0 ' used in cart_invoice.asp 
	adjText = ""

	paypalPaymentURL = "javascript:openPaypalWindow();"
	ccPaymentURL = paypalPaymentURL ' "javascript:choosePayment('cart_order_save.asp?m=3');"
	checkPaymentURL = "javascript:choosePayment('cart_pay_by_check.asp');"
	
'	Only allow US and Canadian orders to pay by credit card	
	creditCardMetdodUrl = paypalPaymentURL
	ccPaymentHtml = "<font color='#990000'>* International orders must use PayPal<br>&nbsp;&nbsp;for credit card payments.</font>"
	
	shipCountry = getShipCountry(ID) ' functions_accounts
	if shipCountry = 840 or shipCountry = 124 then ' only allow US and Canadian orders to pay by credit card
		creditCardMetdodUrl = ccPaymentURL ' credit card
		ccPaymentHtml = "<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""" & ccPaymentURL & """ class='linkMed'>Pay by credit card</a>"
	end if
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--

	function choosePayment(newURL) {
		if ( document.reviewForm.acceptPolicies[0].checked == false) {
			alert('We will not be able to accept your order if you do not accept our policies and procedures.  Please review the policies and select the "Yes, I have read and agree.." option at the top of this web page.');
			window.location.hash='pageTop';
			return;
			}
		
			window.location = newURL;
		}//choosePayment
		
	var submitted = false;
	function openPaypalWindow() {

		if (submitted) {
		    alert("You have already chosen to pay by PayPal. Please wait while PayPal is contacted.");
		    return;
			}
			else {
				submitted = true;
				}
		
		choosePayment('cart_order_save.asp?m=2');
		}// openPaypalWindow
//-->
</script>

<script language="JavaScript">
<!--
//	popup window opener 6/1/5
	var newPopupWindow
	function openPopupWindow(pageName,windowHeight,windowWidth) {
		
		if (!newPopupWindow || newPopupWindow.closed) {
			newPopupWindow=window.open( pageName ,'popup_window','scrollbars,resizable,status,height=' + windowHeight + ',width=' + windowWidth + ',screenX=260,screenY=160' );
			if (!newPopupWindow.opener) {
				newPopupWindow.opener = window;
				}
			} else {
				newPopupWindow.location.href = pageName;
				newPopupWindow.focus();
			}
		} // openPopupWindow
//-->
</script>

<link rel="stylesheet" type="text/css" href="../styles.css">

</head>

<body>

<!--#include virtual='/ssi/banner_cprc.asp'-->

<div align="center"><center>
<table class="tableStyle1m" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td height='26'><a name='pageTop'><%=pageTitle%></a></td>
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
    <td width="<%=tableWidth%>" colspan="<%=colSpan%>"><img src='../images/spacer.gif' width="<%=tableWidth%>" height="1"></td>
  </tr>
  <form method='post' name='reviewForm' action=''>
  <tr>
	<td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;Please take a moment to review our <a href="javaScript:openPopupWindow('../pages/policies.asp?popup=true',600,660);" class='linkMed'>order and shipping policies and procedures</a>.<br>
	&nbsp;&nbsp;&nbsp;<input type='radio' name='acceptPolicies' value='true'>Yes, I have read and agree with the <%=application("companyName")%> policies and procedures.<br>
	&nbsp;&nbsp;&nbsp;<input type='radio' name='acceptPolicies' value='false' checked>No, I do not accept these policies and procedures.</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<!--<a href="<%=creditCardMetdodUrl%>" class="linkMed">Pay by credit card</a>&nbsp;<a href="<%=creditCardMetdodUrl%>"><img src="images/cart/logo_cc_visa.gif" alt="Pay using a Visa card" border="0" width="35" height="23"><img src="images/cart/logo_cc_mastercard.gif" alt="Pay using a MasterCard" border="0" width="35" height="23"><img src="images/cart/logo_cc_amex.gif" alt="Pay using an American Express card" border="0" width="35" height="23"></a>,-->Pay using <a href="<%=paypalPaymentURL%>" class="linkMed">PayPal</a>&nbsp;<a href="<%=paypalPaymentURL%>"><img src="images/cart/logo_cc_visa.gif" alt="Pay using a Visa card" border="0" width="35" height="23"><img src="images/cart/logo_cc_mastercard.gif" alt="Pay using a MasterCard" border="0" width="35" height="23"><img src="images/cart/logo_cc_amex.gif" alt="Pay using an American Express card" border="0" width="35" height="23"><img src="images/cart/logo_cc_discover.gif" alt="Pay using a Discover card" border="0" width="35" height="23"></a> or <a href="<%=checkPaymentURL%>" class='linkMed'>pay with a check or money order</a>.</td>
  </tr>
  </form>
  <tr>
	<td colspan="<%=colSpan%>" align='center'>&nbsp;<br><font color="#990000"><b>Your order is not complete until you choose a payment method.</b></font></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align=center'>
<!--#include virtual="/ssi/cart_invoice.asp"--><%=invoiceHtml%></td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>
<%

'	must go thru cart_invoice.asp to set subTotal
	if isNumeric(subTotal) then subTotal = cDbl(subTotal)
	if not isNumeric(subTotal) then subTotal = 0
'	Add new set subtotal routine

'	if isNumeric(application("orderMinimum")) then application("orderMinimum") = cDbl(application("orderMinimum"))
'	if not isNumeric(application("orderMinimum")) then application("orderMinimum") = 30
	if subTotal < application("orderMinimum") then Response.Redirect("cart_display.asp")' minimum order amount check
	if shipCountry <> 840 and shipCountry <> 124 and subTotal < 150 then Response.Redirect("cart_display.asp?m=1") ' minimum Intl. order amount check
	
%>

<div align="center"><center>
<table class="tableStyle1mtop" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td height='26'><a name='paymentOptions'>Select a payment method</a></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2m" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
  <tr>
	<td width="10"><img src='../images/spacer.gif' width="10" height="2"></td>
	<td width="210"><img src='../images/spacer.gif' width="210" height="2"></td>
	<td width="<%=tableWidth-220%>"><img src='../images/spacer.gif' width="<%=tableWidth-220%>" height="2"></td>
  </tr><!--
  <tr>
	<td>&nbsp;</td>
	<td><%=ccPaymentHtml%></td>
	<td><a href="<%=creditCardMetdodUrl%>"><img src="images/cart/logo_cc_visa.gif" alt="Pay using a Visa card" border="0" width="70" height="46"><img src="images/cart/logo_cc_mastercard.gif" alt="Pay using a MasterCard" border="0" width="70" height="46"><img src="images/cart/logo_cc_amex.gif" alt="Pay using an American Express card" border="0" width="70" height="46"></a></td>
  </tr>-->
  <tr>
	<td>&nbsp;</td>
	<td ><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="<%=paypalPaymentURL%>" class="linkMed">Pay by using Paypal</a></td>
	<td><a href="<%=paypalPaymentURL%>"><img src="images/cart/logo_cc_visa.gif" alt="Pay using a Visa card" border="0" width="70" height="46"><img src="images/cart/logo_cc_mastercard.gif" alt="Pay using a MasterCard" border="0" width="70" height="46"><img src="images/cart/logo_cc_amex.gif" alt="Pay using an American Express card" border="0" width="70" height="46"><img src="images/cart/logo_cc_discover.gif" alt="Pay using a Discover card" border="0" width="70" height="46"></a></td>
  </tr>
  <tr>
	<td>&nbsp;</td>
	<td><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="<%=checkPaymentURL%>" class="linkMed">Pay by check or money order</a></td>
	<td><a href="<%=checkPaymentURL%>"><img src='../images/spacer.gif' alt="Pay by check or money order" border="0" width="117" height="46"></a></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center"><br><b>An invoice you can print for your records will<br>be displayed when the order is completed.</b></td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle1mtop" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td height='26'><a name='paymentOptions'>Order options</a></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2m" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
  <tr>
	<td>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="cart_display.asp" class="linkMed">Remove an item or change an item quantity</a><!-- or <a href="products_display.asp?showLast=true" class="linkMed">continue shopping.</a>--></td>
  </tr>
  <tr>
	<td>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="account_edit.asp" class="linkMed">Change your name or address information.</a></td>
  </tr>
  <tr>
	<td>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="cart_order_shipping_edit.asp" class="linkMed">Change the shipping method or PO num.</a></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center"></td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>