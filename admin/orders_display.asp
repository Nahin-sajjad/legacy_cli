<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("memberAccess") and not session("passAccess") then Response.Redirect("account_login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
'	pageSingle = "order"
	pageSingle = "invoice"
	frameName = "orders"
	tableWidth = 640
	colSpan = 4
	
	pageTitle = "Order Management"
'	pageType = "Order"
	pageType = "Invoice"
	
	orderID = Request.QueryString("orderID")
	if orderID = "" or not isNumeric(orderID) then Response.Redirect( frameName & ".asp?msgCode=1&search=hold")' not a valid orderID#
	if orderID = 0 then Response.Redirect(frameName & ".asp")' not a valid function
	orderID = int(orderID)

	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
'	see if a next/previous link is used
	newOrderID = 0 ' default
	if Request.QueryString("task") = "p" then
		SQL = "SELECT MAX(orderID) AS newOrderID FROM orders WHERE orderID < " & orderID
		rsDB.Open SQL, recordsConn,0,1
		If not rsDB.EOF and not rsDB.BOF then newOrderID = rsDB("newOrderID")
		rsDB.Close
				
		if isNull(newOrderID) then ' no lower order found, wrap around to highest order
			SQL = "SELECT MAX(orderID) AS newOrderID FROM orders WHERE orderID > 0"
			rsDB.Open SQL, recordsConn,0,1
			If not rsDB.EOF and not rsDB.BOF then newOrderID = rsDB("newOrderID")
			rsDB.Close
			
			if isNull(newOrderID) then			
				set rsDB = nothing
				Response.Redirect(frameName & ".asp?msgCode=6")
			end if
		end if		
'		Response.Write("newOrderID=" & newOrderID)
	end if
	
	if Request.QueryString("task") = "n" then
		SQL = "SELECT MIN(orderID) AS newOrderID FROM records.orders WHERE orderID > " & orderID
		rsDB.Open SQL, recordsConn,0,1
		If not rsDB.EOF and not rsDB.BOF then newOrderID = rsDB("newOrderID")
		rsDB.Close
				
		if isNull(newOrderID) then ' no higher order found, wrap around to lowest order
			SQL = "SELECT MIN(orderID) AS newOrderID FROM records.orders WHERE orderID > 0"
			rsDB.Open SQL, recordsConn,0,1
			If not rsDB.EOF and not rsDB.BOF then newOrderID = rsDB("newOrderID")
			rsDB.Close
			
			if isNull(newOrderID) then			
				set rsDB = nothing
				Response.Redirect(frameName & ".asp?msgCode=6")
			end if
		end if		
'		Response.Write("newOrderID=" & newOrderID)
	end if
	if newOrderID <> 0 then orderID = newOrderID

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
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
	function sendEmail ( ) {
		if ( confirm("This will email a copy of this <%=lCase(pageType)%>.  Do you want to proceed?") ) {
			document.emailerForm.submit();
			}
		}
	function sendFax ( ) {
		if ( confirm("This will fax a copy of this <%=lCase(pageType)%>.  Do you want to proceed?") ) {
			document.faxForm.submit();
			}
		}
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; width: 200px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<%
	
	SQL = "SELECT orders.orderMethodID, orders.shipDate, orders.payMethodID, orders.datePaid, orders.dateCancelled, orders.shipNum, orders.appCode, orders.checkNum, orders.dateEmailed, shipping.shipMethod, shipping.colorCode FROM records.orders LEFT JOIN records.shipping ON orders.shipMethodID = shipping.shipMethodID WHERE orderID = " & orderID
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

'		shipText = "<font color='#990000'>This " & pageSingle & " has not been shipped.</font>"
		shipText = "<font color='#990000'>This order has not been shipped.</font>"
		emailShipText = ""
		if isNull(dateCancelled) then shipText = shipText & "&nbsp;<a href='" & frameName & "_ship.asp?orderID=" & orderID & "' class='linkMed'>Ship it now</a>"
		if isDate(shipDate) then
			shipText = "This " & pageSingle & " <font color='#009900'>shipped</font> on " & shipDate & " by <font color='#" & rsDB("colorCode") & "'>" & shipMethod & "</font>. "
			if not isNull(rsDB("shipNum")) then
				shipText = shipText & "&nbsp;&nbsp;Tracking #" & getShipNumLink(shipMethod,rsDB("shipNum"),"") ' functions_formatting
			end if
			emailShipText = "<br>" & shipText
		end if
		
		orderMethodID = rsDB("orderMethodID")
		if isNull(orderMethodID) then orderMethodID = 0
		orderMethodText = orderMethods(orderMethodID)
		
		paymentText = "This '" & orderMethodText & "' " & pageSingle & " has <font color='#990000'>not been paid</font>."
		if Request.QueryString("task") <> "emailOrder" and isNull(dateCancelled) then paymentText = paymentText & "&nbsp;<a href=""javascript:openPopupWindow('orders_pay.asp?orderID=" & orderID & "',520,320);"" class='linkMed'>Pay it now</a>."

'		add expected payment method note
		payMethodID = rsDB("payMethodID")
		payMethodText = getPaymentText(payMethodID) ' functions_formatting
		paymentText = paymentText & "&nbsp;&nbsp;Payment by " & payMethodText & " is expected."

		datePaid = rsDB("datePaid")
		if isDate(datePaid) then
			paymentText = "This '" & orderMethodText & "' " & pageSingle & " has been <font color='#009900'>paid in full</font> by " & payMethodText & " on " & datePaid & ".&nbsp;&nbsp;"
			if not isNull(rsDB("appCode")) then paymentText = paymentText & "Approval code: " & rsDB("appCode") & "&nbsp;"
			if not isNull(rsDB("checkNum")) then paymentText = paymentText & "Check number: " & rsDB("checkNum")
		end if
		
		dateEmailed = rsDB("dateEmailed")
		dateEmailedText = "A copy of this " & lcase(pageType) & " <font color='#990000'</b>has not been emailed</b></font>"
		if isDate(dateEmailed) and dateEmailed <> "" then dateEmailedText = "A copy of this " & lcase(pageType) & " <font color='#009900'</b>has been emailed</b></font> most recently on " & dateEmailed & "."
		
	end if
	rsDB.Close
	set rsDB = Nothing

	invoiceTableWidth = 640
%>
	<!--#include virtual="/ssi/cart_invoice.asp"-->
<%	
	
'	block1Data = getBlockHtmlOpenTable(invoiceTableWidth+4,"") & "<tr><td>" & invoiceHtml & "</td></tr>" & getBlockHtmlCloseTable() & chr(10)
	block1Data = invoiceHtml
	'block1Data = ""
	
	singleEmail = email ' default to customer address from orderID - ssi/cart_invoice
'	Email customer or single email from display page?
	if not isNull(checkNull(Request.Form("singleEmail"),100)) then singleEmail = checkNull(Request.Form("singleEmail"),100)

	if Request.QueryString("task") = "emailOrder" then

		singleEmailSubject = Application("vanityDomainName") & " order #" & orderID
		pageTitle = singleEmailSubject
		
		if not isNull(parseEmail(singleEmail)) then	' valid email address ' ssi/functions_formatting
'			Prepare to email invoice to customer
			block1Title = getBlockHtmlOpenTable(tableWidth+4,"") & getPageTitleBlock(pageTitle,pageIconHtml) & getBlockHtmlCloseTable()' & "&nbsp;"
			block1Heading = ""'<p align='center' class='fontMed'>This order was submitted " & dateAdded & ".<br>" & paymentText & emailShipText & "</p>"
'			block1Heading = getBlockHtmlOpenTable(tableWidth+4,"") & block1Heading & getBlockHtmlCloseTable() & "&nbsp;"
			
'			+++++	Assemble page to email
			htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & block1Title & block1Heading & block1Data & getBlockHtmlFooter()
			'Response.Write ( htmlEmailMessage )
			
'			+++++	Email single email address
			dim emailLeader
			emailLeader = Request.QueryString("emailLeader")
			if not(emailLeader = "no") then 'do not auto send to user if initiated from Resource Center
				if sendEmail(singleEmail, application("orderEmail"),singleEmailSubject,htmlEmailMessage,0) then ' ssi/functions_formatting
					msgCode = 2 ' report emailed
					msgText = "<img src='../images/system/icon_check.gif'>&nbsp;A copy of order #" & orderID & " has been emailed<br>to " & singleEmail & " <font color='#009900'>successfully</font>.<br>&nbsp;"
					
				else
					msgCode = 1 ' mail error
					msgText = "<img src='../images/system/icon_ex.gif'>&nbsp;A copy of the order could not be emailed<br>to " & singleEmail & ".</font><br>There is a <font color='#990000'>problem with email server</font>.<br>&nbsp;"
				end if
			end if
'jw			response.write("<br><b><font color='red'>singleEmail=" & singleEMail & ", adminEmail=" & session("adminEmail") & "</font></b>")
			
			'email copy to user logged in
			'call sendEmail(session("adminEmail"),singleEmail,singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting

			call sendEmail(application("orderEmail"),singleEmail,singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting

'			+++++	Email copy to admin
'			call sendEmail(application("adminEmail"),singleEmail,singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting

'			++++++	Update dateEmailed field in orders table
			set rsDB = Server.CreateObject("ADODB.RecordSet")
			dateEmailedVar = formatDate(date())
			rsDB.Open "UPDATE records.orders SET dateEmailed='" & dateEmailedVar & "' WHERE orderID=" & orderID, recordsConn,1,3
			set rsDB = nothing
			dateEmailedText = "A copy of this " & lcase(pageType) & " <font color='#009900'</b>has been emailed</b></font> most recently on " & dateEmailedVar & "."
			
			else ' singleEmail not valid
				msgCode = 3 ' not valid email address
				msgText = "<img src='../images/system/icon_ex.gif'>&nbsp;A copy of the order could not be emailed.<br>The address " & singleEmail & " <font color='#990000'>is not valid</font>.<br>&nbsp;"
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
	
	if Request.QueryString("type") = "fax" then
'		Prepare email version to fax to supplier
'		if not isNull(checkNull(Request.Form("singleEmail"),100)) then singleEmail = checkNull(Request.Form("singleEmail"),100)
		
		faxEmail = "1-626-584-9500@fax.tc" ' asi fax by default
		singleFaxNum = parsePhoneNum(Request.form("singleFaxNum"))
		if not isNull(singleFaxNum) then
			singleFaxNum = replace(singleFaxNum,"(","-")
			singleFaxNum = replace(singleFaxNum,") ","-")
			singleFaxNum = replace(singleFaxNum,")","-")
			singleFaxNum = replace(singleFaxNum," ","-")
			singleFaxNum = replace(singleFaxNum,"--","-")
			if left(singleFaxNum,1) = "-" then singleFaxNum = "1" & singleFaxNum
			faxEmail = singleFaxNum & "@fax.tc"
		end if
		singleEmailSubject = pageTitle
'		Response.Write("faxEmail=" & faxEmail )
		
'		+++++	Assemble page to email
		htmlEmailMessage = getBlockHtmlHead() & block1Data & getBlockHtmlFooter()
'		Response.Write ( htmlEmailMessage )

'		+++++	Email copy to site admin
'		call sendEmail(application("adminEmail"), application("orderEmail"),singleEmailSubject,htmlEmailMessage,0)

'		+++++	Email to fax system
		if sendEmail(faxEmail, "fax@" & application("domainName"),singleEmailSubject,htmlEmailMessage,0) then ' ssi/functions_formatting
'			email of fax sent
			msgText = "A copy of " & lCase(pageType) & " #" & orderID & " has been faxed<br>to " & singleFaxNum & " <font color='#009900'>successfully</font>.<br>&nbsp;"
		else ' mail error
			msgText = "A copy of " & lCase(pageType) & " #" & orderID & " could not be emailed<br>to " & singleFaxNum & ".</font><br>There is a <font color='#990000'>problem with email server/fax connection</font>.<br>&nbsp;"
		end if
	end if
%>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="fontMed" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>" bgColor="#ffffff">
  <tr>
	<td width="<%=tableWidth%>"><img src="../images/spacer.gif" width="<%=tableWidth%>" height="1"></td>
  </tr>
  <tr>
	<td align="center"><%=msgText%></td>
  </tr>
</table>
</center></div>

<%
	Response.Write(invoiceHtml)
'	Response.Write(block1Data)

	if Request.QueryString("type") <> "print" then ' display 'printer friendly' link
%>
		<div align="center">&nbsp;<br><a href="<%=frameName%>_display.asp?type=print&amp;orderID=<%=orderID%>"><img src="../images/system/icon_printer_friendly.gif" border="0"></a></div>
<%
	end if

	if Request.QueryString("type") <> "print" then ' display options
		
		tableWidth = 600
		colspan = 2
%>
		&nbsp;
		<div align="center"><center>
		<table class="tableStyle2a" width="<%=tableWidth+4%>" border="0" cellpadding="0" cellspacing="0">
		  <tr class="heading2">
		    <td colspan="<%=colSpan%>"><%=pageType%> Status</td>
		  </tr>
		  <tr class="heading2">
			<td width="14"><img src="../images/spacer.gif" width="14" height="1"></td>
			<td width="<%=tableWidth-14%>"><img src="../images/spacer.gif" width="<%=tableWidth-14%>" height="1"></td>
		  </tr>
		<%
			if not isNull(dateCancelled) then ' order was cancelled
				Response.Write("<tr><td><img src='../images/nav_dot_td.gif' width='10' height='18'></td><td align='left'>This order <font color='#990000'>has been cancelled</font> on " & dateCancelled & ".</td></tr>" & chr(10))
				Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer.gif' width='20' height='4'></td></tr>" & chr(10))
			end if
		%>	
		  <tr>
			<td><img src="../images/nav_dot_td.gif" width="10" height="18"></td>
			<td align="left"><%=paymentText%></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="20" height="4"></td>
		  </tr>
		  <tr>
			<td><img src="../images/nav_dot_td.gif" width="10" height="18"></td>
			<td><%=shipText%></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="20" height="4"></td>
		  </tr>
		  <tr>
			<td><img src="../images/nav_dot_td.gif" width="10" height="18"></td>
			<td><%=dateEmailedText%></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="20" height="4"></td>
		  </tr>
		  <tr>
			<td><img src="../images/system/icon_system_orders_edit.gif" width="18" height="18" border="0"></td>
			<td>&nbsp;<a href="<%=frameName%>_edit.asp?ID=<%=invoiceID%>&amp;orderID=<%=orderID%>" class="linkMed">Update or modify this <%=lCase(pageType)%></a>&nbsp;&nbsp;&nbsp;&nbsp;<a href="<%=frameName%>.asp" class="linkMed"><img src="../images/system/icon_system_orders.gif" width="18" height="18" border="0">&nbsp;View all orders</a></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="20" height="4"></td>
		  </tr>
		  <tr>
			<td><img src="../images/system/icon_system_emailer_send.gif" width="18" height="18" border="0"></td>
			<td>&nbsp;<a href="../admin/<%=frameName%>_ship.asp?orderID=<%=orderID%>" class="linkMed">Send shipping info to Customer</a></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="20" height="4"></td>
		  </tr>
		<%
			if session("adminAccess") then
		%>
			  <tr>
				<td><img src="../images/system/icon_system_customers_edit.gif" width="18" height="18"></td>
				<td>&nbsp;<a href="customers_edit.asp?ID=<%=invoiceID%>" class="linkMed">View the account for customer <%=firstName & "&nbsp;" & lastName%></a></td>
			  </tr>
		<%
			end if
		%>
		  <tr>
			<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="20" height="4"></td>
		  </tr>
		  
		  <form method="post" action="<%=frameName%>_display.asp?orderID=<%=orderID%>&amp;task=emailOrder" name="emailerForm">
		  <tr>
			<td valign="top"><img src="../images/nav_dot.gif" width="10" height="18"></td>
			<td>&nbsp;Email this <%=lCase(pageType)%> to:&nbsp;<input type="text" class="editFormTextFormat" size="30" name="singleEmail" value="<%=singleEmail%>">&nbsp;<img src="../images/system/icon_system_emailer_send.gif" width="18" height="18">&nbsp;<a href="javascript:sendEmail();" class="linkMed">Email A Copy</a>&nbsp;&nbsp;<a href="javascript:openPopupWindow('../<%=application("emailerFolder")%>/emailer_address_find.asp?f=emailerForm&amp;n=singleEmail',440,480);" class="linkMed"><img src="../images/system/icon_system_emailer_mailing_list.gif" border="0">&nbsp;Address Finder</a></td>
		  </tr>
		  </form>
		  <!--		  <form method="post" action="<%=frameName%>_display.asp?type=fax&orderID=<%=orderID%>" name="faxForm">		  <tr>			<td valign="top"><img src="../images/nav_dot.gif" width="10" height="18"></td>			<td>&nbsp;Fax a copy of this <%=lCase(pageType)%> to:&nbsp;<input type="text" class="editFormTextFormat" size="30" name="singleFaxNum" value="<%=singleFaxNum%>">&nbsp;<img src="../images/system/icon_fax.gif" width="18" height="18">&nbsp;<a href="javascript:sendFax();" class="linkMed">Fax A Copy</a></td>		  </tr>		  </form>		  -->
		  <tr>
			<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="20" height="4"></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>" align="center" valign="top"><a href="<%=frameName%>_display.asp?orderID=<%=orderID%>&amp;task=p" class="linkMed"><img src="../images/system/icon_arrow_left.gif" height="18" width="18" border="0">&nbsp;Previous <%=pageSingle%></a> | <a href="<%=frameName%>_display.asp?orderID=<%=orderID%>&amp;task=n" class="linkMed">Next <%=pageSingle%>&nbsp;<img src="../images/system/icon_arrow_right.gif" height="18" width="18" border="0"></a></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="20" height="4"></td>
		  </tr>
		</table>
		</center></div>
<%
	end if
%>
<img src="../images/spacer.gif" width="2" height="200">

</body>
</html>