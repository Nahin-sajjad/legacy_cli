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
	
	pageTitle = "Pay by check or money order"
	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_orders.gif' width='18' height='18' border='0'>"

	checkOutStep = 5
	ID = session("memberID")
	
	orderUpdated = false
	addressOK = true
	emailSent = false
	
	if Request.Form("task") = "update" then
		payMethodID = Request.form("payMethodID")
		orderID = Request.form("orderID")
		if isNumeric(orderID) and orderID <> "" then
			appCode = "Check/Money order"
			
			set rsDB = Server.CreateObject("ADODB.Recordset")
			rsDB.Open "UPDATE orders SET appCode = '" & appCode & "' WHERE orderID = " & orderID, recordsConn, 1, 3
			rsDB.Open "UPDATE orders SET cardTypeID = 1 WHERE orderID = " & orderID, recordsConn, 1, 3 ' 1=none
			set rsDB = nothing
			orderUpdated = true
			
			pageTitle = Application("companyName") & " order #" & orderID & " - Payment expected"
			pageTitleHtml = Application("companyName") & " order #" & orderID & "<small><small> - Payment expected</small></small>"
			singleEmailSubject = pageTitle

'			Set the invoiceHtml variable which will be the entire invoice html
'			Sets rsDB object and nothings object
'			Also sets invoice and account variables
			invoiceTableWidth = 600
%>		<!--#include virtual="/ssi/cart_invoice.asp"-->	<%
			singleEmail = email

'			+++++	Prepare to email invoice to customer
			block1Title = getBlockHtmlOpenTable(invoiceTableWidth+4,"") & getPageTitleBlock(pageTitleHtml,pageIconHtml) & getBlockHtmlCloseTable()' & "&nbsp;"
				
			paymentText = "<b>We have received your order and are processing it.</b>"
			paymentText = paymentText & "<br>This order will be shipped when we receive your <b>check or money order payment</b> for " & currencyTest(invoiceTotal) & " (U.S.)"
				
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
				Response.Redirect("cart_error.asp?eCode=10&data=" & orderID)
		end if
		
		if emailSent then emailSentText = "true"
		if orderUpdated then orderUpdatedText = "true"
		if addressOK then addressOKText = "true"
				
'		Response.Write("<html><head></head><body onLoad='document.forms[0].submit();'>" & chr(10))
'		Response.Write("<div align='center'><img src='../images/spacer.gif' width='10' height='10'><br><a href='../index.asp' name='pageTop'><img src='../images/banner.gif' border='0'></a><br><img src='../images/spacer.gif' width='10' height='800'></div>" & chr(10))

		Response.Write("<html><head></head><body onLoad='document.forms[0].submit();' background='../images/background.gif'>" & chr(10))
'		Response.Write("<html><head></head><body background='../images/background.gif'>" & chr(10))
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
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" type="text/css" href="../styles.css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 80px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad='document.payByCheck.checkNum.focus();'>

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
    <td width="<%=tableWidth%>" colspan='<%=colSpan%>'><img src='../images/spacer.gif' width="<%=tableWidth%>" height="1"></td>
  </tr>
  
<form method="post" action="cart_order_save.asp?m=1" name='payByCheck'>
  
  <tr>
    <td colspan='<%=colSpan%>'><b>If you have a check number, enter it here:</b>&nbsp;<input type="text" class='editFormTextFormat' name="checkNum" size="15" maxlength='15'></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'>Click the 'Submit Your Order' button on this page and an invoice will be displayed.<br>&nbsp;<br><font color='#990000'><b>Print the completed invoice and send it with your payment to:</b></font></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>

  <tr>
    <td colspan='<%=colSpan%>' align='center'><%=Application("companyName")%><br><%=Application("companyAddress")%><br><%=Application("cityStateZip")%></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>' align='center'><input type="submit" class='submit' value="Submit Your Order" id='submit1' name='submit1' onClick="document.payByCheck.submit1.value='Please wait while the order is processed'"></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'>If you have any questions please contact us at:<br><%=Application("phoneNum")%>, or<br>email <a href="mailto:<%=application("orderEmail")%>?subject=<%=Application("domainName")%> info" class='linkMed'><%=application("orderEmail")%></a></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'>The <%=Application("companyName")%> address is printed on the invoice and a copy of the invoice will be emailed to you as well.</td>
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
<%
	end if ' task = update
%>
