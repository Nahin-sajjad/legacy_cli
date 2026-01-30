<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	Use passAccess check if admin area in SSL
	if not Session("passAccess") then Response.Redirect("login.asp?task=logout")
'	do not use check if admin not SSL.  The session variables reset when going to https:// SSL page
	
	orderEdit = checkNull(Request.QueryString("orderEdit"),"t/f") ' coming from admin/orders_edit.asp page
	orderEditString = ""
	if orderEdit then orderEditString = "true"
	
	orderID = checkNull(Request.QueryString("orderID"),"longInt") ' only use orderID in URL for first time to page
	if isNull(orderID) then orderID = checkNull(Request.Form("USER2"),"longInt") ' On both PRI payByCCform and updateForm forms
	if isNull(orderID) then Response.Redirect("orders_pay_messages.asp?mCode=0")

	if orderID = 0 then ' new orders with no orderID yet
		ID = checkNull(Request.QueryString("ID"),"longInt") ' only use ID in URL for first time to page
		if isNull(ID) then ID = checkNull(Request.Form("USER3"),"longInt") ' On both PRI payByCCform and updateForm forms
		if isNull(ID) then Response.Redirect("orders_pay_messages.asp?mCode=1")

		invoiceTotal = checkNull(Request.QueryString("invoiceTotal"),"num") ' only use in URL for first time to page
		if isNull(invoiceTotal) then invoiceTotal = checkNull(Request.Form("USER4"),"num") ' On both PRI payByCCform and updateForm forms
		if isNull(invoiceTotal) then Response.Redirect("orders_pay_messages.asp?mCode=2")
	end if
	
'	Response.Write("<br>orderID=" & orderID)
			
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "order"
	frameName = "orders"
	tableWidth = 280
	colSpan = 2
	pageTitle = "Payment Options"

'	Used to set return URL from credit card charge system
'	On local machine or ssl layer on web server?
	pageName = "https://www2551.ssldomain.com/" & replace(application("domainName"),".com","") & "/admin/" & frameName & "_pay.asp"
	if not session("onWeb") then pageName = "https://" & Request.ServerVariables("SERVER_NAME") & "/" & Request.ServerVariables("PATH_INFO")'("orders_pay.asp")
	
'	Set defaults
	dateAdded = date()
	datePaid = date()
	transactionID = ""
	cardTypeID = 0 ' unknown
	sendTheEmail = true
	if orderEdit then sendTheEmail = false
	
	showForms = true
'	newOrderAdded = false ' only accessed through orders_edit.asp page
	chargeOK = false
	msgText = "" ' datePiad recorded
	msgText2 = "" ' email sent
	
'	Was the date paid updateForm form submitted?
	updatePaymentInfo = checkNull(Request.form("updatePaymentInfo"),"t/f")
	if updatePaymentInfo then ' payment info update from (update) submitted
		datePaid = checkNull(Request.Form("datePaid"),"date")
		if isNull(datePaid) then datePaid = date()
		payMethodID = Request.Form("payMethodID")
		sendTheEmail = checkNull(Request.Form("USER1"),"t/f") ' match PRI pass-through field name

		appCode = checkNull(Request.Form("appCode"),20)
		transactionID = checkNull(Request.Form("transactionID"),10)
		checkNum = checkNull(Request.Form("checkNum"),15)
		cardTypeID = 0 ' unknown
	end if

'	Was the Credit Card charge payByCCform form submitted?

'	Fields PRI Expects To Receive:
'	*MerchantID		Number			8	Your Assigned Number by Us
'	*Amount			Currency		8	Amount of sale including decimal point
'	*REFID			Text			10	Your Reference Number
'	*CCRURL			Text			60	Option 1 - URL to redirect after processing transaction 
'	*AccountNo		Text			17	Credit Card Account Number
'	*CCMonth		Number			2	Month Credit Card Expires
'	*CCYear			Number			2	Year Credit Card Expires
'	*NameonAccount	Text			30	Name on Credit Card
'	*AVSADDR		Text			30	Address of Card Holder
'	*AVSZIP			Text			10	Postal Code of Card Holder

'	Fields sent back to your Redirect that were sent CCRURL Field: PRI
'		For Failures:
'			TransID			Number	8	Transaction ID Assigned by PRI
'			RefNo			Text	10	Reference Number that was sent by you
'			Auth			Text	10	Declined
'			Notes			Text	20	Text Description of the Failures
'		For Success:
'			TransID			Number	8	Transaction ID Assigned by PRI
'			RefNo			Text	10	Reference Number that was sent by you
'			Auth			Text	10	Authorization Code Sent Back From Processor

'	The form submits to a PRI URL and then they post a form back to us
	chargeOrder = checkNull(Request.QueryString("chargeOrder"),"t/f")
	if chargeOrder then ' resubmit form (payByCCform) from credit card charge submitted
		payMethodID = 3 ' Credit card
		sendTheEmail = checkNull(Request.Form("USER1"),"t/f") ' match PRI pass-through field name

		appCode = checkNull(Request.Form("Auth"),20) ' PRI
		if isNull(appCode) then appCode = "Declined"
		transactionID = checkNull(Request.Form("transID"),10) ' PRI
		if isNull(transactionID) then transactionID = ""
		checkNum = null
		cardTypeID = 0 ' unknown: PRI does not support
		
	'	Response.Write("<br>appCode=" & appCode)
		if appCode = "Declined" then ' PRI
			declinedReason = Request.Form("Notes") ' PRI
			else
				chargeOK = true ' charge made successfully
	'			if orderID = 0 then newOrderAdded = true ' prepare to show window and jScript to copy info to opener document form
		end if
	end if

	set rsDB = server.CreateObject("ADODB.Recordset")
	
'	Is this charge being made as a new order being added from the admin area?
	if orderID = 0 then ' ID and invoiceTotal already set and verified
		pageInfo = "New order"
		else
			pageInfo = "Order #" & orderID
			if not updatePaymentInfo and not chargeOrder then ' first time to page
				SQL = "SELECT orders.ID, orders.invoiceTotal FROM records.orders WHERE orderID=" & orderID
'				Response.Write( sql )
				rsDB.Open SQL,recordsConn,0,1
				if not rsDB.EOF then ' get ID and invoiceTotal from orders table
					
					ID = checkNull(rsDB("ID"),"longInt")
					if isNull(ID) then
						rsDB.Close
						set rsDB = nothing
						Response.Redirect("orders_pay_messages.asp?mCode=5")
					end if
										
					invoiceTotal = checkNull(rsDB("invoiceTotal"),"num")
					if isNull(invoiceTotal) then
						rsDB.Close
						set rsDB = nothing
						Response.Redirect("orders_pay_messages.asp?mCode=6")
					end if
					
					else ' no record found
						rsDB.Close
						set rsDB = nothing
						Response.Redirect("orders_pay_messages.asp?mCode=7")
				end if
				rsDB.Close

				else ' not first time to page, orderID <> 0, form submitted
					ID = checkNull(Request.Form("USER3"),"longInt") ' On both PRI payByCCform and updateForm forms
					if isNull(ID) then Response.Redirect("orders_pay_messages.asp?mCode=3")

					invoiceTotal = checkNull(Request.Form("USER4"),"num") ' On both PRI payByCCform and updateForm forms
					if isNull(invoiceTotal) then Response.Redirect("orders_pay_messages.asp?mCode=4")
			end if		
	end if ' orderID = 0
	
'	Retrieve customer info using ID #
	SQL = "SELECT account.firstName, account.lastName, account.email, accountInfo.billAdd, accountInfo.billZip FROM accountInfo INNER JOIN account ON accountInfo.ID = account.ID WHERE account.ID=" & ID
	if orderID > 0 then SQL = "SELECT orders.dateAdded, account.firstName, account.lastName, account.email, accountInfo.billAdd, accountInfo.billZip FROM (records.accountInfo INNER JOIN records.account ON accountInfo.ID = account.ID) LEFT JOIN records.orders ON account.ID=orders.ID WHERE account.ID=" & ID
	
'	Response.Write( sql )
	rsDB.Open SQL,recordsConn,0,1
	if not rsDB.EOF then
		firstName = rsDB("firstName")
		lastName = rsDB("lastName")
		fullName = firstName & " " & lastName
		if isNull(firstName) and isNull(lastName) then fullName = "Name Unknown"
		email = rsDB("email")
		billAdd = rsDB("billAdd")
		billZip = rsDB("billZip")
		
		if orderID > 0 then dateAdded = rsDB("dateAdded")
		
		else
			rsDB.Close
			set rsDB = nothing
			Response.Redirect("orders_pay_messages.asp?mCode=8")
	end if
	rsDB.Close

	pageInfo = pageInfo & " for " & fullName
	
	if updatePaymentInfo or chargeOK then ' info entered or charge made
		showForms = false
		if orderID > 0 then ' update db
			
			rsDB.open "SELECT orders.orderID, orders.payMethodID, orders.appCode, orders.transactionID, orders.checkNum, orders.datePaid, orders.dateCancelled, orders.cardTypeID FROM records.orders WHERE orderID=" & orderID, recordsConn,1 ,3
			rsDB("datePaid") = datePaid
			rsDB("payMethodID") = payMethodID
			rsDB("dateCancelled") = null ' cleanup ??records
			
			rsDB("appCode") = appCode
			rsDB("transactionID") = transactionID
			rsDB("checkNum") = checkNum
			rsDB("cardTypeID") = cardTypeID ' cardTypeID' 0=unknown,1=none,2=visa,3=mastercard=4=amex,5=discover
			
			rsDB.update
			rsDB.close
			
			msgText = "Order #" & orderID & " has been<br>recorded as paid on " & datePaid & " <font color='#009900'>successfully</font>.<br>&nbsp;"
			
		end if
		
	'	if newOrderAdded then msgText = "The charge has been made <font color='#009900'>successfully</font>.<br>&nbsp;"
		if orderEdit then msgText = "The charge has been made <font color='#009900'>successfully</font>.<br>&nbsp;"
		if appCode <> "" then msgText = msgText & "<br>Approval code:&nbsp;" & appCode & "<br>&nbsp;"
		if transactionID <> "" then msgText = msgText & "<br>Transaction ID:&nbsp;" & transactionID & "<br>&nbsp;"
		
		msgText2 = "No payment received<br>email has been sent"
		if sendTheEmail then
		'	firstName = vbCrLf
		'	spacePos = (inStr(fullName," ")-1)
		'	if spacePos > 1 then firstName = left(fullName,spacePos) & "," & vbCrLf & vbCrLf
			emailMsg = fullName & "," & vbCrLf & vbCrLf & "Thank you for your payment of order #" & orderID & "." & vbCrLf & vbCrLf
		'	emailMsg = emailMsg & "We will notify you when your order has shipped." & vbCrLf & "Please feel free to contact us with any questions." & vbCrLf & vbCrLf
			emailMsg = emailMsg & "Please feel free to contact us with any questions." & vbCrLf & vbCrLf
			emailMsg = emailMsg & Application("companyName") & vbCrLf
			emailMsg = emailMsg & Application("companyAddress") & vbCrLf
			emailMsg = emailMsg & Application("cityStateZip") & vbCrLf
			emailMsg = emailMsg & Application("phoneNum") & vbCrLf
	
			emailSubject = Application("domainName") & " " & pageInfo & " payment received"
		
			if sendEmail(email,Application("mainEmail"),emailSubject,emailMsg,1) then ' ../ssi/functions_formatting
				msgText2 = "A payment received<br>email has been sent <font color='#009900'>successfully</font>.<br>&nbsp;"
				else ' not a valid email address
					msgText2 = "The customer email address was not valid<br>and a payment received email <font color='#990000'>could not be sent</font>.<br>&nbsp;"
			end if
			
		end if ' sendTheEmail
	end if ' updatePaymentInfo or chargeOK
		
	set rsDB = Nothing
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--

	function send() {
		if (validate(document.updateForm)) {
			document.updateForm.submit();
			}
		return;
		}
	
	function updateOpener(subDatePaid,subAppCode,subPayMethodID,subTID) {
		opener.window.document.editForm.datePaid.value = subDatePaid;
		opener.window.document.editForm.appCode.value = subAppCode;
		opener.window.document.editForm.transactionID.value = subTID;
		opener.window.document.editForm.payMethodID.options[2].selected=true; // credit card
		opener.window.focus();
		window.close();
		}
		
	function validate(form) {
		// datePaid
		if (form.datePaid.value.length < 3 ) {
			alert("Please enter the date this order was paid.");
			form.datePaid.focus();
			form.datePaid.select();
			return (false);
			}

		// payMethodID
		if (form.payMethodID.options[form.payMethodID.selectedIndex].value == 0 ) {
			alert("Please select a payment method from the drop down menu.");
			form.payMethodID.focus();
			form.payMethodID.select();
			return (false);
			}
			
		return true;
		}// validate
	
	function send2() {
		if (validate2()) { document.payByCCform.submit(); }  // Submit form
	    return;
		}// send

	function validate2() {
		form = document.payByCCform;	
		
		// NameonAccount
		var NameonAccount = (form.NameonAccount.value)
		if ( NameonAccount.length < 3 ) {
			alert("Please enter your full name as it appears on the credit card. ( min 3 chars.)");
			form.NameonAccount.focus();
			form.NameonAccount.select();
			return (false);
			}

		// AVSADDR
		var AVSADDR = (form.AVSADDR.value)
		if ( AVSADDR.length < 3 ) {
			alert("Please enter the address your credit card bill is sent to.");
			form.AVSADDR.focus();
			form.AVSADDR.select();
			return (false);
			}

		// AVSZIP
		var AVSZIP = (form.AVSZIP.value)
		if ( AVSZIP.length < 3 ) {
			alert("Please enter the zip code your credit card bill is sent to.");
			form.AVSZIP.focus();
			form.AVSZIP.select();
			return (false);
			}

		// AccountNo
		var AccountNo = (form.AccountNo.value)
		if ( AccountNo.length < 15 || AccountNo.length > 16 ) { // 15 digits for AMEX
	//	if ( AccountNo.length != 16 ) { // 16 digits for Visa/MC
			alert("Please enter the credit card number you would like to bill this order to. (15 or 16 characters)");
			form.AccountNo.focus();
			form.AccountNo.select();
			return (false);
			}
					
		// CCMonth
		var CCMonth = (form.CCMonth)
		if ( CCMonth.options[CCMonth.selectedIndex].value == 0) {// validate drop down selection
			alert("Please select the month your credit card expires in from the drop down menu.");
			CCMonth.focus();
			return (false);
			}
					
		// CCYear
		var CCYear = (form.CCYear)
		if ( CCYear.options[CCYear.selectedIndex].value == 0) {// validate drop down selection
			alert("Please select the year your credit card expires in from the drop down menu.");
			CCYear.focus();
			return (false);
			}
		
		return true;
		}// validate
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; width: 170px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; width: 120px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; width: 80px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat2 { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; width: 120px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background="../images/background.gif" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<div align="center"><a href="javascript:opener.window.focus();window.close();"><img src="../images/banner_logo.gif" border="0" WIDTH="90" HEIGHT="70"></a></div>

<div align="center"><center>
<table class="tableStyle2a" border="0" cellspacing="0" cellpadding="0" width="<%=tableWidth%>">
  <tr class="heading2">
	<td class="tableStyle2aDiv" width="150"><img src="../images/spacer.gif" width="150" height="1"></td><!-- Change -->
	<td class="tableStyle2aDiv" width="<%=tableWidth-150%>"><img src="../images/spacer.gif" width="<%=tableWidth-150%>" height="1"></td><!-- order# -->
  </tr>
  <tr class="tableHeading2">
	<td colspan="<%=colSpan%>" height="18"><%=pageInfo%></td>
  </tr>
<%
	if showForms then ' display payment option forms
%>
	  <form method="post" action="<%=frameName%>_pay.asp?orderEdit=<%=orderEditString%>" id="updateForm" name="updateForm">
	  <input type="hidden" name="updatePaymentInfo" value="true">
	  <input type="hidden" name="USER2" value="<%=orderID%>">
	  <input type="hidden" name="USER3" value="<%=ID%>">
	  <input type="hidden" name="USER4" value="<%=invoiceTotal%>">
	
	  <tr>
		<td colspan="<%=colSpan%>" align="left" height="18">Order submitted <%=dateAdded%></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>" align="left" height="18">Order total:&nbsp;$<%=invoiceTotal%></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;&nbsp;Date paid:&nbsp;<font class="formFieldReq">*</font></td>
		<td><input type="text" class="editFormTextFormatShort" name="datePaid" value="<%=datePaid%>" size="10">&nbsp;</td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;&nbsp;Payment method:&nbsp;<font class="formFieldReq">*</font></td>
		<td>
		  <select class="editFormSelectFieldFormat2" name="payMethodID" onChange="document.updateForm.appCode.focus();">
			<option value="0">- Select</option>
			<option value="2">PayPal</option>
			<option value="3">Credit card</option>
			<option value="1">Check / MO.</option>
			<option value="4">Cash</option>
			<option value="6">Bank wire</option>
			<option value="5">Other</option>
		</select>&nbsp;</td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;&nbsp;Approval code:&nbsp;</td>
		<td><input type="text" class="editFormTextFormatShort" name="appCode" value="<%=appCode%>" size="15" maxlength='20'>&nbsp;</td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;&nbsp;Transaction ID:&nbsp;</td>
		<td><input type="text" class="editFormTextFormatShort" name="transactionID" value="<%=transactionID%>" size="15" maxlength='10'>&nbsp;</td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;&nbsp;Check number:&nbsp;</td>
		<td><input type="text" class="editFormTextFormatShort" name="checkNum" value="<%=checkNum%>" size="15">&nbsp;</td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>" align="center" height="22"><input type="checkbox" name="USER1" value="true" <%if sendTheEmail then Response.write(" checked")%>>&nbsp;Yes, send a payment received email</td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>" align="center" height="22"><input type="button" class="submit" name="b1" value="Record The Payment Information" onClick="send();"></td>
	  </tr>
	</table>
	</center></div>
	
	</form>
	&nbsp;
	
	<div align="center"><center>
	<table class="tableStyle2a" border="0" cellspacing="0" cellpadding="0" width="<%=tableWidth%>">
	  <tr class="heading2">
		<td class="tableStyle2aDiv" width="100"><img src="../images/spacer.gif" width="100" height="1"></td><!-- Change -->
		<td class="tableStyle2aDiv" width="<%=tableWidth-100%>"><img src="../images/spacer.gif" width="<%=tableWidth-100%>" height="1"></td><!-- order# -->
	  </tr>
	  <tr class="tableHeading2">
		<td colspan="<%=colSpan%>" height="18"><b>Credit card payment:</td>
	  </tr>
	  
	<form method="post" action="https://webservices.primerchants.com/billing/TransactionCentral/processCC.asp" name="payByCCform">

	<!--<input type="hidden" name="MerchantID" value="10011">--><!--test-->
	<input type="hidden" name="MerchantID" value="12345">
	<input type="hidden" name="Amount" value="$<%=invoiceTotal%>">
	<input type="hidden" name="REFID" value="<%=orderID%>">
	<input type="hidden" name="REGKEY" value="xx">
	<input type="hidden" name="USER2" value="<%=orderID%>">
	<input type="hidden" name="USER3" value="<%=ID%>">
	<input type="hidden" name="USER4" value="<%=invoiceTotal%>">
	<input type="hidden" name="CCRURL" value="<%=pageName%>?orderEdit=<%=orderEditString%>&amp;chargeOrder=true">
<%
	if chargeOrder and not chargeOK then ' card was declined
		Response.Write("<tr><td align='center' height='22' colspan='" & colSpan & "'><img src='../images/system/icon_ex.gif'>&nbsp;<font color='#990000'><b>The charge was declined.</b></font><br>" & declinedReason & "</td></tr>")
	end if
%>
  </tr>
  <tr>
	<td height="22">&nbsp;&nbsp;Name:&nbsp;<font class="formFieldReq">*</font></td>
	<td><input type="text" class="editFormTextFormat" name="NameonAccount" value="<%=firstName & " " & lastName%>" size="20" maxlength="30"></td>
  </tr>
  <tr>
    <td height="22">&nbsp;&nbsp;Address:&nbsp;<font class="formFieldReq">*</font></td>
    <td><input type="text" class="editFormTextFormat" size="20" name="AVSADDR" value="<%=billAdd%>" maxlength="30"></td>
  </tr>
  <tr>
    <td height="22">&nbsp;&nbsp;Zip code:&nbsp;<font class="formFieldReq">*</font></td>
    <td><input type="text" class="editFormTextFormat" size="10" name="AVSZIP" value="<%=billZip%>" maxlength="10"></td>
  </tr>
  <tr>
    <td height="22">&nbsp;&nbsp;Card #:&nbsp;<font class="formFieldReq">*</font></td>
    <td><input type="text" class="editFormTextFormat" size="20" name="AccountNo" value maxlength="16"></td>
  </tr>
  <tr>
    <td height="22">&nbsp;&nbsp;Exp. date:&nbsp;<font class="formFieldReq">*</font></td>
    <td><select class="editFormSelectFieldFormat" name="CCMonth">
		<option value>- Month</option>
		<option value="01">(01) January</option>
		<option value="02">(02) February</option>
		<option value="03">(03) March</option>
		<option value="04">(04) April</option>
		<option value="05">(05) May</option>
		<option value="06">(06) June</option>
		<option value="07">(07) July</option>
		<option value="08">(08) August</option>
		<option value="09">(09) September</option>
		<option value="10">(10) October</option>
		<option value="11">(11) November</option>
		<option value="12">(12) December</option>
		</select><img src='../images/spacer.gif' width='10' height='10'><select class="editFormSelectFieldFormat" name="CCYear">
		<option value>- Year</option><%
		for c = year(date()) to year(date()) + 10
			Response.Write("<option value='" & right(cStr(c),2) & "'>" & c & "</option>" & chr(10))
		next
		%></select>
		</td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>" align="center">&nbsp;<br><input type="checkbox" name="USER1" value="true" <%if sendTheEmail then Response.write(" checked")%>>&nbsp;Yes, send a payment received email</td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>" align="center" height="22"><input type="button" class="submit" name="b2" value="Charge And Record Payment Information" onClick="send2();"></td>
	  </tr>
  </form>
<%
	end if
	
	if msgText <> "" and msgText2 <> "" then Response.Write("<tr><td colspan='" & colSpan & "'>&nbsp;</td></tr>" & chr(10))
  			  			
  	call displayMsg(msgText) ' ../ssi/functions_extras
  	call displayMsg(msgText2) ' ../ssi/functions_extras
  			
 ' 	if newOrderAdded then
  	if orderEdit and not showForms then
%><!--	  <tr>		<td colspan="<%=colSpan%>" align="center">This is a new order and an orderID<br>has not been created yet.</td>	  </tr>	  <tr>		<td colspan="<%=colSpan%>" align="center">&nbsp;<br>Approval code:&nbsp;<%=appCode%></td>	  </tr>-->
	  <tr>
		<td colspan="<%=colSpan%>" align="center">&nbsp;<br><input type="button" class="submit" name="button1" value="Update The Order" onClick="javascript:updateOpener('<%=datePaid%>','<%=appCode%>','<%=payMethodID%>','<%=transactionID%>');"></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>" align="center">&nbsp;</td>
	  </tr>

<%
	end if
%>

</table>
</center></div>
<p align="center"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javaScript:opener.window.focus();window.close();" class="linkMed">Close this window</a>&nbsp;<img src="../images/nav_dot.gif" width="10" height="18"></p>

</body>
</html>
