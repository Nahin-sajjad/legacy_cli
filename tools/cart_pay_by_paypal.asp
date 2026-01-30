<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	menuName = "cart"
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%

'	+++++	Define page vars
	extraWidth = 12
	tableWidth = 680 - extraWidth
	colSpan = 2
	
	pageTitle = "Pay for your order using PayPal"
	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_orders.gif' width='18' height='18' border='0'>"

	checkOutStep = 5
	
	orderUpdated = false
	addressOK = true
	emailSent = false
	
'	Used to set return URL from secure paypal system
'	On local machine or ssl layer on web server?
	pageName = "http://" & Request.ServerVariables("SERVER_NAME") & Request.ServerVariables("PATH_INFO")
		
'	if Request.Form("task") = "update" then
	if Request.querystring("task") = "update" then ' upgrade to IPN system
'		payMethodID = Request.form("payMethodID")
		payMethodID = 2
'		orderID = Request.form("orderID")
		orderID = Request.querystring("orderID") ' upgrade to IPN system
		
		if isNumeric(orderID) and orderID <> "" then
			appCode = "Paypal" ' get real payPal appcode in future
			cardTypeID = 1 ' unknown ' get real payPal appcode in future
			transactionID = "0" ' get real payPal appcode in future
				
			set rsDB = Server.CreateObject("ADODB.Recordset")	
			rsDB.Open "UPDATE orders SET appCode = """ & appCode & """ WHERE orderID = " & orderID, recordsConn, 1, 3
			rsDB.Open "UPDATE orders SET datePaid = '" & formatDate(date()) & "' WHERE orderID = " & orderID, recordsConn, 1, 3
			rsDB.Open "UPDATE orders SET cardTypeID = " & cardTypeID & " WHERE orderID = " & orderID, recordsConn, 1, 3
			rsDB.Open "UPDATE orders SET transactionID = " & transactionID & " WHERE orderID = " & orderID, recordsConn, 1, 3
			set rsDB = nothing
			orderUpdated = true
			
'			jScript = "opener.opener.window.focus();window.close();"' for framed site

			pageTitle = Application("companyName") & " order #" & orderID & " - PayPal payment made"
			pageTitleHtml = Application("companyName") & " order #" & orderID & "<small><small> - PayPal payment made</small></small>"
			singleEmailSubject = pageTitle
			
'			Set the invoiceHtml variable which will be the entire invoice html
'			Sets rsDB object and nothings object
'			Also sets invoice and account variables
			
			invoiceTableWidth = 600
			
%>			<!--#include virtual="/ssi/cart_invoice.asp"--><%
			singleEmail = email

'			+++++	Prepare to email invoice to customer
			block1Title = getBlockHtmlOpenTable(invoiceTableWidth+4,"") & getPageTitleBlock(pageTitleHtml,pageIconHtml) & getBlockHtmlCloseTable()' & "&nbsp;"
				
			paymentText = "<b>We have received your order and are processing it.</b>"
			paymentText = paymentText & "<br>This order has been paid for online using PayPal."
						
			block1Heading = "<p align='center' class='fontMed'>This order was submitted " & now() & ".<br>" & paymentText & "</p>"
'			block1Heading = getBlockHtmlOpenTable(invoiceTableWidth+4,"") & block1Heading & getBlockHtmlCloseTable() & "&nbsp;"
			
			if not isNull(parseEmail(singleEmail)) then	' valid email address ' ssi/functions_formatting
				
'				Assemble page to email
				htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & block1Title & block1Heading & invoiceHtml & getBlockHtmlFooter()
'				Response.Write ( htmlEmailMessage )
			
'				Email to single customer email address
				if sendEmail(singleEmail, application("orderEmail"),singleEmailSubject,htmlEmailMessage,0) then ' ssi/functions_formatting
					emailSent = true
					
'					++++++	Update dateEmailed field in orders table
					set rsDB = Server.CreateObject("ADODB.RecordSet")
					rsDB.Open "UPDATE orders SET dateEmailed='" & formatDate(date()) & "' WHERE orderID=" & orderID, recordsConn,1,3
					set rsDB = nothing
			
				end if

				else ' singleEmail not valid
					addressOK = false
			end if

'			+++++	Prepare to email invoice to website administrators
			block2Title = getBlockHtmlOpenTable(invoiceTableWidth+4,"") & getPageTitleBlock(pageTitleHtml & "&nbsp;<small><small>(Admin copy)</small></small>",pageIconHtml) & getBlockHtmlCloseTable()' & "&nbsp;"

'			Assemble page to email
			htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & block2Title & block1Heading & invoiceHtml & getBlockHtmlFooter()
'			Response.Write ( htmlEmailMessage )
	
'			+++++	Email copy to to the site owner and admin
			call sendEmail(application("orderEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting
'			call sendEmail(application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting

			else ' no orderID - error
				Response.Redirect("cart_error.asp?eCode=12&data=" & orderID)
		end if
		
		if emailSent then emailSentText = "true"
		if orderUpdated then orderUpdatedText = "true"
		if addressOK then addressOKText = "true"
				
'		Response.Write("<html><head></head><body onLoad='document.forms[0].submit();'>" & chr(10))
'		Response.Write("<div align='center'><img src='../images/spacer.gif' width='10' height='10'><br><a href='../index.asp' name='pageTop'><img src='../images/banner.gif' border='0'></a><br><img src='../images/spacer.gif' width='10' height='800'></div>" & chr(10))
		Response.Write("<html><head></head><body onLoad='document.forms[0].submit();' background='../images/background.gif'>" & chr(10))
		Response.Write("<div align='center'><img src='../images/spacer.gif' width='10' height='800'></div>" & chr(10))
		Response.Write("<form method='post' action='cart_order_confirm.asp' id='form1' name='form1'>" & chr(10))
		Response.Write("<input type='hidden' name='payMethodID' value=""" & payMethodID & """>" & chr(10))
		Response.Write("<input type='hidden' name='orderID' value=""" & orderID & """>" & chr(10))
		Response.Write("<input type='hidden' name='orderUpdated' value=""" & orderUpdatedText & """>" & chr(10))
		Response.Write("<input type='hidden' name='addressOK' value=""" & addressOKText & """>" & chr(10))
		Response.Write("<input type='hidden' name='emailSent' value=""" & emailSentText & """>" & chr(10))
		
		Response.Write("<noscript><input type='submit' class='submit' value='Click here to complete the order' id='submit1' name='submit1'></noscript>" & chr(10))
		Response.Write("</form></body></html>" & chr(10))
		Response.flush

		else ' show main page
			payMethodID = Request.form("payMethodID")
			orderID = Request.form("orderID")
			
			set rsDB = Server.CreateObject("ADODB.Recordset")
'			get customer info and invoice total
			SQL = "SELECT account.*, accountInfo.*, orders.invoiceTotal FROM (accountInfo INNER JOIN account ON accountInfo.ID = account.ID) INNER JOIN orders ON orders.ID = account.ID WHERE orders.orderID = " & orderID
			rsDB.Open SQL,recordsConn,0,1
			if rsDB.BOF and rsDB.EOF then ' no order found
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect("cart_error.asp?eCode=11&data=" & orderID)
			end if
	
			invoiceTotal = 0
			if isNumeric(rsDB("invoiceTotal")) then invoiceTotal = round(rsDB("invoiceTotal"),2)
			
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			email = rsDB("email")
			phoneNum = rsDB("phoneNum")
			billAdd = rsDB("billAdd")
			billAdd2 = rsDB("billAdd2")
			billCity = rsDB("billCity")
			billState = rsDB("billState")
			billZip = rsDB("billZip")
			rsDB.close
			set rsDB = nothing
			
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="javascript">
<!--
	function send() {
		document.paypalForm.submit();
		}
//-->
</script>

<link rel="stylesheet" type="text/css" href="../styles.css">

</head>

<body onLoad="send();">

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
    <td width="<%=tableWidth%>"><img src='../images/spacer.gif' width="<%=tableWidth%>" height="1"></td>
  </tr>
  
<!-- Begin PayPal form -->
  <form action="https://www.paypal.com/cgi-bin/webscr" method="post" id="paypalForm" name="paypalForm">
	<input TYPE="hidden" NAME="cmd" VALUE="_ext-enter">
	<input TYPE="hidden" NAME="redirect_cmd" VALUE="_xclick">
	<input TYPE="hidden" NAME="first_name" VALUE="<%=firstName%>">
	<input TYPE="hidden" NAME="email" VALUE="<%=email%>">
	<input TYPE="hidden" NAME="last_name" VALUE="<%=lastName%>">
	<input TYPE="hidden" NAME="address1" VALUE="<%=billAdd%>">
	<input TYPE="hidden" NAME="address2" VALUE="<%=billAdd2%>">
	<input TYPE="hidden" NAME="city" VALUE="<%=billCity%>">
	<input TYPE="hidden" NAME="state" VALUE="<%=billState%>">
	<input TYPE="hidden" NAME="zip" VALUE="<%=billZip%>">
	<input TYPE="hidden" NAME="item_name" VALUE="<%=Application("companyName")%> order <%=orderID%>">
	<input TYPE="hidden" NAME="amount" VALUE="<%=invoiceTotal%>">
	<input TYPE="hidden" NAME="currency_code" VALUE="USD">
	<input TYPE="hidden" NAME="business" VALUE="asiPaypal@<%=Application("domainName")%>">
	<input TYPE="hidden" NAME="return" VALUE="<%=pageName%>?task=update&orderID=<%=orderID%>">
	<input TYPE="hidden" NAME="cancel_return" VALUE="http://<%=Request.ServerVariables("SERVER_NAME") & Application("cartFolder")%>/cart_display.asp"><!-- Cancellation re-direct -->
	
</form>
<!-- End PayPal form -->

  <tr>
	<td align="center"><p>The PayPal website is being contacted and you will<br>be transferred there as soon as it loads.</p>
  </tr>
  <noscript>
  <tr>
	<td align="center"><p>Your browser does not support JavaScript or we would submit<br>your order to PayPal automatically.<br>Please press the 'Submit Your Order' button to use Paypal<br>to securely supply your credit card information.</p>
  </tr>
  <tr>
	<td align="center"><input type="submit" class="submit" value="Submit Your Order" id="submit1" name="submit1"><br>&nbsp;</td>
  </tr>
  <tr>
	<td align="center"><font color="#990000"><p>If you do not press submit your order will be erased.</p></font></td>
  </tr>
  <tr>
    <td align="center"><a href="https://secure.paypal.com/verified/pal=paypal@<%=Application("domainName")%>" target="_blank"><img SRC="images/cart/logo_paypal_verify.gif" width="50" height="60" BORDER="0" ALT="Official PayPal Seal"></a></td>
  </tr><!-- End Official PayPal Seal -->
  </noscript>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

<img src='../images/spacer.gif' width="1" height="400">

</body>
</html>
<%
	end if
%>