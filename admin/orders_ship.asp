<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	This page is used to record the date an order has shipped.
'	It also creates an email that can be sent to customers
'	notifying them that their order has been shipped

	Response.Buffer = true
	if not Session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "order"
	pageMultiple = "orders"
	frameName = "orders"
	tableWidth = 600
	colspan = 2
		
	spaceSingle = "<br>" ' vbCrLf
	spaceDouble = "<br>&nbsp;<br>" ' vbCrLf & vbCrLf
	
	pageTitle = "Shipping"
	basePageTitle = "<a href='orders.asp' class='linkHeading'>Order Management:</a>&nbsp;"

	orderID = Request.QueryString("orderID")
	if not isNumeric(orderID) then Response.Redirect("orders.asp?msgCode=1")' not valid orderID#
	
'	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	pageIconHtml = "<img src='../images/spacer.gif' width='18' height='18' border='0'>"
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
	function recordDateOnly(){
		document.editForm.emailNotice.checked = false;
		document.editForm.submit();	
		}
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 80px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 160px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatLong { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 420px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 100px; width: 420px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<%
'	+++++++	retrieve order info from database
	Set rsDB = Server.CreateObject("ADODB.RecordSet")
	SQL = "SELECT orders.ID, orders.groupCode, orders.dateAdded, orders.invoiceTotal, orders.shipDate, orders.shipMethodID, orders.shipCostTotal, orders.shipNum, orders.payMethodID, orders.appCode, orders.datePaid, account.firstName, account.lastName, account.email, shipping.shipMethod FROM (records.orders LEFT JOIN records.account ON orders.ID = account.ID) LEFT JOIN records.shipping ON orders.shipMethodID = shipping.shipMethodID WHERE orderID = " & orderID
'	Response.Write("SQL=" & sql)
	rsDB.Open SQL,recordsConn,1,3
	If not rsDB.EOF And not rsDB.BOF Then
		ID = rsDB("ID")
		dateAdded = rsDB("dateAdded")
		if dateAdded = "" or isNull(dateAdded) then dateAdded = "unknown"

		groupCode = rsDB("groupCode")
		
		invoiceTotal = rsDB("invoiceTotal")
		if invoiceTotal = "" or isNull(invoiceTotal) then invoiceTotal = "&nbsp;"
				
		shipDate = rsDB("shipDate")
	'	if not isNull(shipDate) then
	'		rsDB.Close
	'		set rsDB = Nothing
	'		Response.Redirect( frameName & "_display.asp?orderID=" & orderID )' already shipped
	'		else
	'			shipDate = date()
	'	end if
	
		shipMethodID = rsDB("shipMethodID")
		shipMethod = rsDB("shipMethod")
		shipCostTotal = rsDB("shipCostTotal")
		shipNum = rsDB("shipNum")
		
		orderText = "retail"
		
		payMethodID = rsDB("payMethodID")
		payMethodText = getPaymentText(payMethodID) ' functions_formatting
		
		paymentText = "<font color='#990000'>A payment by " & payMethodText & " is expected.</font><br>"
		if payMethodID <> 4 then paymentText = paymentText & "Approval code " & rsDB("appCode") & "<br>"
		
		datePaid = rsDB("datePaid")
		if isDate(datePaid) then paymentText = "<font color='#009900'>Paid in full</font> by " & payMethodText & " on " & datePaid & "."
	
		firstName = rsDB("firstName")
		lastName = rsDB("lastName")
		fullName = firstName & "&nbsp;" & lastName
		fullName = "<a href='customers_edit.asp?ID=" & ID & "'>" & fullName & "</a>"
		emailTo = rsDB("email")
	
	end if
	rsDB.Close
	set rsDB = Nothing
	
'	+++++++	set email defaults	
	emailFrom = application("orderEmail")
	emailSubject = Application("companyInitials") & " order number " & orderID & " completed"
	if not isNull(groupCode) and groupCode <> "" then emailSubject = emailSubject & " (Group " & groupCode & ")"
	
	mailHeader = firstName & " " & lastName & "," & spaceDouble
'	comments = "Your order from " & Application("companyName") & " is being shipped by " & shipMethod & " on " & shipDate & "."
	comments = "Your order from the " & Application("companyName") & " is complete as of:&nbsp;"' & shipDate & "."
	if not isNull(groupCode) and groupCode <> "" then comments = comments & vbCrLf & "This order is associated with group " & groupCode & "."
	
	if inStr(shipMethod,"UPS") > 0 then
		comments = comments & spaceDouble & "Contact UPS at 1-800-pick-ups or http://www.ups.com." & vbCrLf
		comments = comments & "** A link to the tracking number will be added here.**"
	end if

	mailFooter = "Thanks for your order." & spaceSingle & "Please feel free to contact us with any questions." & spaceDouble
	mailFooter = mailFooter & Application("companyName") & spaceSingle
	mailFooter = mailFooter & Application("companyAddress") & spaceSingle
	mailFooter = mailFooter & Application("cityStateZip") & spaceSingle
	mailFooter = mailFooter & Application("phoneNum") & spaceSingle
	
'	+++++++	Record the ship date and tracking number
	if Request.QueryString("ship") then
		Set rsDB = Server.CreateObject("ADODB.RecordSet")
		shipDate = Request.Form("shipDate")
		if not isDate(shipDate) then shipDate = date()
		SQL = "UPDATE records.orders SET shipDate = '" & formatDate(shipDate) & "' WHERE orderID=" & orderID
		rsDB.Open SQL,recordsConn,0,1' record ship date
			
		emailSubject = Request.Form("emailSubject")
		
		comments = Request.Form("comments")
		comments = replace(comments,"** A link to the tracking number will be added here.**","")
				
		shipMethod = Request.Form("shipMethod")
		shipNum = checkNull(Request.Form("shipNum"),20)
		if not isNull(shipNum) then
			SQL = "UPDATE orders SET shipNum='" & shipNum & "' WHERE orderID=" & orderID
			rsDB.Open SQL,recordsConn,0,1
			
			shipNumText = "The tracking number is " & getShipNumLink(shipMethod,shipNum,"") & "." ' functions_formatting
			shipNumText = shipNumText & spaceSingle & "If the tracking number above is a link you may click that link to track your order."
	
		end if
		
		set rsDB = Nothing
		
		mailBody = mailHeader & comments & spaceDouble & shipNumText & spaceDouble & mailFooter
		mailBody = "<tr><td>" & mailBody & "</td></tr>"
'		+++++	Assemble page to email
		htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & getBlockHtmlOpenTable(tableWidth,"fontMed") & mailBody & getBlockHtmlCloseTable() & getBlockHtmlFooter() ' functions_formatting
'		Response.Write ( htmlEmailMessage )

'		++++++++ send email if requested
		if Request.Form("emailNotice") then call sendEmail(emailTo,emailFrom,emailSubject,htmlEmailMessage,0)

		Response.Redirect( frameName & "_display.asp?orderID=" & orderID )
	end if ' record ship date

'	Display ship form

%>
<form method='post' action="<%=frameName%>_ship.asp?ship=true&orderID=<%=orderID%>" id='editForm' name='editForm'>

<div align='center'><center>
<table class='tableStyle2a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='<%=tableWidth-100%>'><img src='../images/spacer.gif' width='<%=tableWidth-100%>' height='1'></td>
    <td width='100'><img src='../images/spacer.gif' width='100' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right' valign='bottom'><%=pageIconHtml%></td>
  </tr>
  <tr class='formField'>
    <td colspan='<%=colSpan%>'><%
		Response.Write("<p>Order number " & orderID & " is a " & orderText & " order placed on " & dateAdded & "<br>" & paymentText & "</p>")
		Response.Write("<p>" & currencyTest(shipCostTotal) & " will be charged to ship this order by " & shipMethod & ".</font></p>")
		%></td>
  </tr>
  <tr class='formField'>
	<td colspan='<%=colSpan%>'><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='<%=frameName%>_edit.asp?orderID=<%=orderID%>&task=updateShip' class='linkMed'>Update the shipping method</a><br>&nbsp;<br></td>
  </tr>
  <tr class='formField'>
	<td colspan='<%=colSpan%>'>Date this group is closed or order will ship:&nbsp;<input type='text' class='editFormTextFormatShort' name='shipDate' value="<%=shipDate%>" size='10'>&nbsp;&nbsp;<input type='button' class='submit' name='dateOnly' value='Record The Date Only' onClick='recordDateOnly()'><br>&nbsp;<br></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='heading2'>
    <td colspan="<%=colSpan%>" width='<%=tableWidth%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='1'></td>
  </tr>
  <tr class='heading2'>
	<td colspan="<%=colSpan%>" height='22'>Shipping Email Notice</td>
  </tr>
  <tr class='formField'>
    <td colspan='<%=colSpan%>'><b>This is what the shipping email will look like:</b><br>&nbsp;</td>
  </tr>
  <tr class='formField'>
	<td><b>&nbsp;To:&nbsp;</b></td>
	<td><%=emailTo%></td>
  </tr>
  <tr class='formField'>
	<td><b>&nbsp;From:&nbsp;</b></td>
	<td><%=emailFrom%></td>
  </tr>
  <tr class='formField'>
	<td><b>&nbsp;Subject:&nbsp;</b></td>
	<td><input type='text' class='editFormTextFormatLong' name='emailSubject' value='<%=emailSubject%>' size='65'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr class='formField'>
	<td align='right' valign='top'><b></b></td>
	<td><%=replace(mailHeader,chr(13) & chr(10),"<br>")%></td>
  </tr>

	<input type='hidden' name="shipMethod" value="<%=shipMethod%>" size='30'></td>

  <tr class='formField'>
	<td valign='top'><b>&nbsp;Comments:&nbsp;</b></td>
	<td><textarea class='editFormTextAreaFormat' name="comments" cols='55' rows='6' wrap="virtual" size="250"><%=comments%></textarea></td>
  </tr>
  <tr class='formField'>
	<td><b>&nbsp;Tracking #:&nbsp;</b></td>
	<td><input type='text' class='editFormTextFormat' name='shipNum' value='<%=shipNum%>' size='30' maxlength='20'></td>
  </tr>
  <tr class='formField'>
	<td valign='top'><b>&nbsp;Footer:&nbsp;</b></td>
	<td><%=replace(mailFooter,chr(13) & chr(10),"<br>")%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr class='formField'>
	<td align='right' valign='top'><input type='checkbox' name='emailNotice' value='true' checked></td>
	<td>Yes, send the customer this email when the ship date is recorded.</a></td>
  </tr>
  <tr class='formField'>
	<td align='right' valign='top'><b></b></td>
	<td><input type='submit' class='submit' value='Record the ship date and send the email' name='s1'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
</table>
</center></div>

</form>
				
<!--#include virtual='/ssi/footer_admin.asp'-->

<p>&nbsp;</p>

</body>
</html>
