<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	tableWidth = 600
	colSpan = 4
	
	pageTitle = "Customer order display"
	pageType = "Order"

	orderID = Request.QueryString("orderID")
	if orderID = "" or not isNumeric(orderID) then Response.Redirect( "account2.asp")' not a valid orderID#
	if orderID = 0 then Response.Redirect("account2.asp")' not a valid function
	orderID = int(orderID)
	
	ID = getAccountID(orderID) ' for cart_invoice
	
	Set rsDB = Server.CreateObject("ADODB.RecordSet")

	orderMethodCount = 10 ' use in admin/orders_display, admin/orders_edit, and store/account_order_display.asp
	dim orderMethods(10)
	orderMethods(0) = "N/A"
	orderMethods(1) = "Website"
	orderMethods(2) = "Phone"
	orderMethods(3) = "Fax"
	orderMethods(4) = "In person"
	orderMethods(5) = "Other method"
	orderMethods(6) = "Email"
	orderMethods(7) = "ASI Admin"
	orderMethods(8) = "Group request form"
	orderMethods(9) = "Auto-bill (Daily)"
	orderMethods(10) = "Group close (RC)"
	
	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_orders.gif' width='18' height='18' border='0'>"
%>
<html>
<head>
<!--#include virtual='/ssi/responsive/head3.asp'-->
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
	function sendEmail ( ) {
		if ( confirm("This will email a copy of this <%=lCase(pageType)%>.  Do you want to proceed?") ) {
			document.emailOrder.submit();
			}
		}		
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 200px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body>
<!--#include virtual='/ssi/navBarRC.asp'-->

<%
	
	SQL = "SELECT orders.ID, orders.orderTypeID, orders.orderMethodID, orders.shipDate, orders.payMethodID, orders.datePaid, orders.dateCancelled, orders.shipNum, orders.appCode, orders.checkNum, shipping.shipMethod FROM records.orders LEFT JOIN records.shipping ON orders.shipMethodID = shipping.shipMethodID WHERE orderID = " & orderID
'	Get account.ID to verify against session("memberID")
'	Response.Write("SQL=" & sql)
	rsDB.Open SQL,recordsConn,1,3
	
	If not rsDB.EOF And not rsDB.BOF then
		dateCancelled = rsDB("dateCancelled") ' used by other functions
		
		shipDate = rsDB("shipDate")
		if shipDate = "" or isNull(shipDate) then shipDate = "&nbsp;"
		if shipDate <> "&nbsp;" then 
			pageSingle = "invoice"
			pageTitle = "Invoice Management"
			pageType = "Invoice"
		end if
		
		shipMethod = rsDB("shipMethod")
		if shipMethod = "" or isNull(shipMethod) then shipMethod = "&nbsp;"

		shipText = "<font color='#990000'>This order has not been shipped.</font>"
	'	if isNull(dateCancelled) then shipText = shipText & "&nbsp;<a href='" & frameName & "_ship.asp?orderID=" & orderID & "' class='linkMed'>Ship it now</a>"
		if isDate(shipDate) then
			shipText = "This " & lCase(pageType) & " <font color='#009900'>shipped</font> on " & shipDate & " by " & shipMethod & ". "
			if not isNull(rsDB("shipNum")) then
				shipText = shipText & "&nbsp;&nbsp;Tracking #" & getShipNumLink(shipMethod,rsDB("shipNum"),"") ' functions_formatting
			end if
		end if
		
		orderTypeID = rsDB("orderTypeID")
		orderMethodID = rsDB("orderMethodID")
		if isNull(orderMethodID) then orderMethodID = 0
		orderMethodText = orderMethods(orderMethodID)
			
		paymentText = "This " & lCase(pageType) & " has <font color='#990000'>not been paid</font>."
'		paymentText = "This '" & orderMethodText & "' " & lCase(pageType) & " has <font color='#990000'>not been paid</font>."
'		if Request.QueryString("task") <> "emailOrder" and isNull(dateCancelled) then paymentText = paymentText & "&nbsp;<a href=""javascript:openPopupWindow('orders_pay.asp?orderID=" & orderID & "',520,320);"" class='linkMed'>Pay it now</a>."

'		add expected payment method note
		payMethodID = rsDB("payMethodID")
		payMethodText = getPaymentText(payMethodID) ' functions_formatting
		paymentText = paymentText & "&nbsp;&nbsp;Payment by " & payMethodText & " is expected."

		datePaid = rsDB("datePaid")
		if isDate(datePaid) then
		'	paymentText = "This '" & orderMethodText & "' " & lCase(pageType) & " has been <font color='#009900'>paid in full</font> by " & payMethodText & " on " & datePaid & ".&nbsp;&nbsp;"
			paymentText = "This " & lCase(pageType) & " has been <font color='#009900'>paid in full</font> by " & payMethodText & " on " & datePaid & ".&nbsp;&nbsp;"
			if not isNull(rsDB("appCode")) then paymentText = paymentText & "Approval code: " & rsDB("appCode") & "&nbsp;"
			if not isNull(rsDB("checkNum")) then paymentText = paymentText & "Check number: " & rsDB("checkNum")
		end if
			
		if session("memberID") <> rsDB("ID") then ' make sure this order belongs to this customer
			rsDB.Close
			set rsDB = Nothing
			Response.Redirect("account2.asp?msgCode=3")
		end if

		else ' no order found
			rsDB.Close
			set rsDB = Nothing
			Response.Redirect("account2.asp?msgCode=4")
	end if
	rsDB.Close
	set rsDB = Nothing
	
'	if orderTypeID = 2 then ' RFQ
'		paymentText = "This is a Request For Quote"
'		shipText = "No items have been shipped"
'	end if
	
	invoiceTableWidth = 600
%>
	<!--#include virtual="/ssi/cart_invoice.asp"-->
<%	
	
'	block1Data = getBlockHtmlOpenTable(tableWidth+4,"") & "<tr><td>" & invoiceHtml & "</td></tr>" & getBlockHtmlCloseTable() & chr(10)
	block1Data = invoiceHtml
	
	singleEmail = email ' default to customer address from orderID - ssi/cart_invoice
'	Email customer or single email from display page?
	if not isNull(checkNull(Request.Form("singleEmail"),100)) then singleEmail = checkNull(Request.Form("singleEmail"),100)

	if Request.QueryString("task") = "emailOrder" then

		singleEmailSubject = Application("domainName") & " " & lCase(pageType) & " #" & orderID
		pageTitle = singleEmailSubject
		
		if not isNull(parseEmail(singleEmail)) then	' valid email address ' ssi/functions_formatting
'			Prepare to email invoice to customer
			block1Title = getBlockHtmlOpenTable(tableWidth+4,"") & getPageTitleBlock(pageTitle,pageIconHtml) & getBlockHtmlCloseTable()' & "&nbsp;"
			block1Heading = ""'<p align='center' class='fontMed'>This order was submitted " & dateAdded & ".<br>" & paymentText & "</p>"
'			block1Heading = getBlockHtmlOpenTable(tableWidth+4,"") & block1Heading & getBlockHtmlCloseTable() & "&nbsp;"
			
'			+++++	Assemble page to email
			htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & block1Title & block1Heading & block1Data & getBlockHtmlFooter()
'			Response.Write ( htmlEmailMessage )
			
'			+++++	Email single email address
			if sendEmail(singleEmail, application("orderEmail"),singleEmailSubject,htmlEmailMessage,0) then ' ssi/functions_formatting
				msgCode = 2 ' report emailed
				msgText = "<img src='../images/system/icon_check.gif'>&nbsp;A copy of " & lCase(pageType) & " #" & orderID & " has been emailed<br>to " & singleEmail & " <font color='#009900'>successfully</font>.<br>&nbsp;"
				else
					msgCode = 1 ' mail error
					msgText = "<img src='../images/system/icon_ex.gif'>&nbsp;A copy of the " & lCase(pageType) & " could not be emailed<br>to " & singleEmail & ".</font><br>There is a <font color='#990000'>problem with email server</font>.<br>&nbsp;"
			end if

			else ' singleEmail not valid
				msgCode = 3 ' not valid email address
				msgText = "<img src='../images/system/icon_ex.gif'>&nbsp;A copy of the " & lCase(pageType) & " could not be emailed.<br>The address " & singleEmail & " <font color='#990000'>is not valid</font>.<br>&nbsp;"
		end if
		
		newRecord = checkNull(Request.QueryString("newRecord"),"t/f") '  coming from a/orders_edit.asp save
		if newRecord then 
'			Prepare to email invoice to website administrators
			block2Title = getBlockHtmlOpenTable(tableWidth+4,"") & getPageTitleBlock(pageTitle & "&nbsp;<small><small>(Admin copy)</small></small>",pageIconHtml) & getBlockHtmlCloseTable()' & "&nbsp;"

'			+++++	Assemble page to email
			htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & block2Title & block1Heading & block1Data & getBlockHtmlFooter()
'			Response.Write ( htmlEmailMessage )
			
'			+++++	Email copy to to the site owner and admin
			call sendEmail(application("orderEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting
'			call sendEmail(application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting
			
		end if
	end if ' Request.QueryString("task") = "emailOrder"
%>

<!--#include virtual='/ssi/banner_popup.asp'-->
  
<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>' bgColor='#ffffff'>
  <tr>
	<td width='<%=tableWidth%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='1'></td>
  </tr>
  <tr>
	<td align='center'><%=msgText%></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>' bgColor='#ffffff'>
  <tr>
	<td width='<%=tableWidth%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='1'></td>
  </tr>
  <tr>
	<td><%=invoiceHtml%></td>
  </tr>
</table>
</center></div>
&nbsp;
<%
	colspan = 2
%>
<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth+4%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='heading2'>
    <td colspan='<%=colSpan%>'>Order status:</td>
  </tr>
  <tr class='heading2'>
	<td width='14'><img src='../images/spacer.gif' width='14' height='1'></td>
	<td width='<%=tableWidth-14%>'><img src='../images/spacer.gif' width='<%=tableWidth-14%>' height='1'></td>
  </tr>
<%
	if not isNull(dateCancelled) then ' order was cancelled
		Response.Write("<tr><td><img src='../images/nav_dot_td.gif' width='10' height='18'></td><td align='left'>This order <font color='#990000'>has been cancelled</font> on " & dateCancelled & ".</td></tr>" & chr(10))
		Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer.gif' width='20' height='4'></td></tr>" & chr(10))
	end if
%>	
  <tr>
	<td><img src='../images/nav_dot_td.gif' width='10' height='18'></td>
	<td align='left'><%=paymentText%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='20' height='4'></td>
  </tr>
  <!--<tr>
	<td><img src='../images/nav_dot_td.gif' width='10' height='18'></td>
	<td><%=shipText%></td>
  </tr>-->
  <!--
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='20' height='4'></td>
  </tr>
  <tr>
	<td><img src='../images/nav_dot_td.gif' width='10' height='18'></td>
	<td><a href="javascript:opener.window.focus();opener.window.location.href='account.asp';opener.window.focus();window.close();" class='linkMed'>View your customer account</a></td>
  </tr>-->
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='20' height='4'></td>
  </tr>
  
  <form method='post' action='account_order_display.asp?orderID=<%=orderID%>&task=emailOrder' name='emailOrder'>
  <tr>
	<td><img src='../images/nav_dot.gif' width='10' height='18'></td>
	<td>Email this <%=pageType%> to:&nbsp;<input type='text' size='30' name='singleEmail' value='<%=singleEmail%>'>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href="javascript:sendEmail();" class='linkMed'>Email copy.</a></td>
  </tr>
  </form>  
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/responsive/footer.asp'-->

</body>
</html>