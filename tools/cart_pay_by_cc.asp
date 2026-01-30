<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	menuName = "cart"
	
	' get invoiceTotal
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%

'	+++++	Define page vars
	extraWidth = 12
	tableWidth = 680 - extraWidth
	colSpan = 3
	
	pageTitle = "Pay for your order using a credit card"
	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_orders.gif' width='18' height='18' border='0'>"

	checkOutStep = 5

	orderUpdated = false
	addressOK = true
	emailSent = false
	
	declinedCard = false

'	Used to set return URL from credit card charge system
'	On local machine or ssl layer on web server?
	pageName = "https://www2551.ssldomain.com/" & replace(application("domainName"),".com","") & "/" & application("cartFolder") & "/cart_pay_by_cc.asp"
	if not session("onWeb") then pageName = "http://" & Request.ServerVariables("SERVER_NAME") & "/" & Request.ServerVariables("PATH_INFO")
				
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
	
	orderID = Request.form("USER1") ' PRI
	task = Request.form("USER2") ' PRI
	payMethodID = Request.form("USER3") ' PRI
		
	if task = "update" then
	'	payMethodID = Request.form("payMethodID") ' PRI
	'	orderID = Request.form("orderID") ' PRI
		if isNumeric(orderID) and orderID <> "" then
	'		orderID = Request.Form("RefNo") ' use from querystring now
			appCode = checkNull(Request.Form("Auth"),"20") ' PRI
			cardTypeID = 1 ' Not returnable by PRI
			transactionID = checkNull(Request.Form("TransID"),"10") ' PRI
				
			if appCode = "Declined" then
				Notes = Request.Form("Notes") ' PRI
		'		if Notes <> "" then Notes = server.urlEncode(Notes)
				declinedCard = true
				else
					set rsDB = Server.CreateObject("ADODB.Recordset")
					rsDB.Open "UPDATE orders SET appCode = '" & appCode & "' WHERE orderID = " & orderID, recordsConn, 1, 3
					rsDB.Open "UPDATE orders SET datePaid = '" & formatDate(date()) & "' WHERE orderID = " & orderID, recordsConn, 1, 3
					rsDB.Open "UPDATE orders SET cardTypeID = " & cardTypeID & " WHERE orderID = " & orderID, recordsConn, 1, 3
					rsDB.Open "UPDATE orders SET transactionID = " & transactionID & " WHERE orderID = " & orderID, recordsConn, 1, 3
					set rsDB = nothing
					orderUpdated = true

					pageTitle = Application("companyName") & " order #" & orderID & " - Credit Card payment made"
					pageTitleHtml = Application("companyName") & " order #" & orderID & "<small><small> - Credit Card payment made</small></small>"
					singleEmailSubject = pageTitle

'					Set the invoiceHtml variable which will be the entire invoice html
'					Sets rsDB object and nothings object
'					Also sets invoice and account variables
					invoiceTableWidth = 600
					
%>					<!--#include virtual="/ssi/cart_invoice.asp"--><%
					singleEmail = email

'					+++++	Prepare to email invoice to customer
					block1Title = getBlockHtmlOpenTable(invoiceTableWidth+4,"") & getPageTitleBlock(pageTitleHtml,pageIconHtml) & getBlockHtmlCloseTable()' & "&nbsp;"
				
					paymentText = "<b>We have received your order and are processing it.</b>"
					paymentText = paymentText & "<br>Your credit card has been charged " & currencyTest(invoiceTotal) & " (U.S.)"
				
					block1Heading = "<p align='center' class='fontMed'>This order was submitted " & now() & ".<br>" & paymentText & "</p>"
'					block1Heading = getBlockHtmlOpenTable(invoiceTableWidth+4,"") & block1Heading & getBlockHtmlCloseTable() & "&nbsp;"
			
					if not isNull(parseEmail(singleEmail)) then	' valid email address ' ssi/functions_formatting
				
'						Assemble page to email
						htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & block1Title & block1Heading & invoiceHtml & getBlockHtmlFooter()
'						Response.Write ( htmlEmailMessage )
			
'						Email to single customer email address
						if sendEmail(singleEmail, application("orderEmail"),singleEmailSubject,htmlEmailMessage,0) then ' ssi/functions_formatting
							emailSent = true
					
'							++++++	Update dateEmailed field in orders table
							set rsDB = Server.CreateObject("ADODB.RecordSet")
							rsDB.Open "UPDATE orders SET dateEmailed='" & formatDate(date()) & "' WHERE orderID=" & orderID, recordsConn,1,3
							set rsDB = nothing
			
						end if

						else ' singleEmail not valid
							addressOK = false
					end if		

'					+++++	Prepare to email invoice to website administrators
					block2Title = getBlockHtmlOpenTable(invoiceTableWidth+4,"") & getPageTitleBlock(pageTitleHtml & "&nbsp;<small><small>(Admin copy)</small></small>",pageIconHtml) & getBlockHtmlCloseTable()' & "&nbsp;"

'					Assemble page to email
					htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & block2Title & block1Heading & invoiceHtml & getBlockHtmlFooter()
'					Response.Write ( htmlEmailMessage )
	
'					+++++	Email copy to to the site owner and admin
					call sendEmail(application("orderEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting
'					call sendEmail(application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting
					
					if emailSent then emailSentText = "true"
					if orderUpdated then orderUpdatedText = "true"
					if addressOK then addressOKText = "true"
							
'					Response.Write("<html><head></head><body onLoad='document.forms[0].submit();'>" & chr(10))
'					Response.Write("<div align='center'><img src='../images/spacer.gif' width='10' height='10'><br><a href='../index.asp' name='pageTop'><img src='../images/banner.gif' border='0'></a><br><img src='../images/spacer.gif' width='10' height='800'></div>" & chr(10))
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
				
			end if ' appCode = "Declined"
			
			else ' no orderID - error
				Response.Redirect("cart_error.asp?eCode=13&data=" & orderID)
		end if ' isNumeric(orderID)
		
	end if ' task = upate
	
	if task <> "update" then ' first time to page
		payMethodID = Request.form("payMethodID")
		orderID = Request.form("orderID")
'		orderID = Request.QueryString("orderID")
	end if
	
	if task <> "update" or declinedCard = true then
		Set rsDB = Server.CreateObject("ADODB.RecordSet")

'		Get customer info and invoice total
'		Order aready saved

		SQL = "SELECT account.ID, account.firstName, account.lastName, accountInfo.billAdd, accountInfo.billZip, orders.invoiceTotal FROM (accountInfo INNER JOIN account ON accountInfo.ID = account.ID) LEFT JOIN orders ON account.ID = orders.ID WHERE orders.orderID = " & orderID
'		SQL = "SELECT account.*, accountInfo.*, orders.invoiceTotal FROM (accountInfo INNER JOIN account ON accountInfo.ID = account.ID) INNER JOIN orders ON orders.ID = account.ID WHERE orders.orderID = " & orderID
		rsDB.Open SQL,recordsConn,0,1
		if rsDB.BOF and rsDB.EOF then ' no order found
			rsDB.Close
			set rsDB = Nothing
			Response.Redirect("cart_error.asp?eCode=4&data=" & orderID)
		end if
	
		invoiceTotal = 0
		if isNumeric(rsDB("invoiceTotal")) then invoiceTotal = round(rsDB("invoiceTotal"),2)

		ID = rsDB("ID")
		firstName = rsDB("firstName")
		lastName = rsDB("lastName")
		billAdd= rsDB("billAdd")
		billZip = rsDB("billZip")
	
		rsDB.close
		set rsDB = nothing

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
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" type="text/css" href="../styles.css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 180px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 80px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 70px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat2 { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 100px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

<script language="JavaScript">
<!--
	
	function send() {
		if (validate()) { document.payByCCform.submit(); }  // Submit form
	    return;
		}// send

	function validate() {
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
		
		form.submit1.value='Please wait while the order is processed';
		
		return true;
		}// validate
//-->
</script>
	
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

<!--	old URL	<form method="post" action="https://www.oc2net.net/billing/TransactionCentral/processcreditcard.asp?" name="payByCCform">	-->
  <form method="post" action="https://webservices.primerchants.com/billing/TransactionCentral/processCC.asp" name="payByCCform">

  <input type="hidden" name="MerchantID" value="14750">
  <input type="hidden" name="Amount" value="$<%=invoiceTotal%>">
  <input type="hidden" name="REFID" value="<%=orderID%>">
  <input type="hidden" name="REGKEY" value="DQJS9SKNBFLTB8HQ">
  <input type="hidden" name="CCRURL" value="<%=pageName%>">

  <input type="hidden" name="USER1" value="<%=orderID%>">
  <input type="hidden" name="USER2" value="update">
  <input type="hidden" name="USER3" value="<%=payMethodID%>">
	  
  <tr>
    <td width="160"><img src='../images/spacer.gif' width="160" height="1"></td>
	<td width="<%=tableWidth-160-160%>"><img src='../images/spacer.gif' width="<%=tableWidth-160-160%>" height="1"></td>
	<td width="160"><img src='../images/spacer.gif' width="160" height="1"></td>
  </tr>
<%
	if declinedCard then ' card was declined
		Response.Write("<tr><td align='center' height='22' colspan='" & colSpan & "'>&nbsp;<br><font color='#990000'><b>Your credit card could not be billed properly.</b></font><br>" & Notes & "<br>&nbsp;</td></tr>")
	end if
%>
  </tr>
  <tr>
	<td align="center" colspan="<%=colSpan%>" height="22"><b><%=currencyTest(invoiceTotal)%> will be charged to your credit card.</b></td>
  </tr>
  <tr>
	<td align="center" colspan="<%=colSpan%>" height="22">We accept Visa, Mastercard and American Express</td>
  </tr>
  <tr>
	<td align="center" colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;Name on credit card:&nbsp;<font class="formFieldReq">*</font></td>
	<td><input type="text" class="editFormTextFormat" name="NameonAccount" value="<%=firstName & " " & lastName%>" size="40" maxlength="30"></td>
	<td rowspan='6' align="center"><img src="images/cart/logo_cc_visa.gif" alt="Pay using a Visa card" border="0" width="70" height="46">
	<br><img src="images/cart/logo_cc_mastercard.gif" alt="Pay using a MasterCard" border="0" width="70" height="46">
	<br><img src="images/cart/logo_cc_amex.gif" alt="Pay using an American Express card" border="0" width="70" height="46"></td>
  </tr>
  <tr>
    <td height="22">&nbsp;Billing address:&nbsp;<font class="formFieldReq">*</font></td>
    <td><input type="text" class="editFormTextFormat" size="40" name="AVSADDR" value="<%=billAdd%>" maxlength="30"></td>
  </tr>
  <tr>
    <td height="22">&nbsp;Billing zip code:&nbsp;<font class="formFieldReq">*</font></td>
    <td><input type="text" class="editFormTextFormatShort" size="10" name="AVSZIP" value="<%=billZip%>" maxlength="10">&nbsp;&nbsp;&nbsp;<font class="formFieldReq">* Required fields</font></td>
  </tr>
  <tr>
    <td height="22">&nbsp;Credit card number:&nbsp;<font class="formFieldReq">*</font></td>
    <td><input type="text" class="editFormTextFormat" size="20" name="AccountNo" value maxlength="16"></td>
  </tr>
  <tr>
    <td height="22">&nbsp;Expiration date:&nbsp;<font class="formFieldReq">*</font></td>
    <td><select class="editFormSelectFieldFormat2" name="CCMonth">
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
		</select><img src='../images/spacer.gif' width="10" height="10"><select class="editFormSelectFieldFormat" name="CCYear">
		<option value>- Year</option><%
		for c = year(date()) to year(date()) + 10
			Response.Write("<option value='" & right(cStr(c),2) & "'>" & c & "</option>" & chr(10))
		next
		%></select>
		</td>
  </tr>
  <tr>
	<td align="center" colspan="<%=colSpan-1%>">&nbsp;</td>
  </tr>
  <tr>
	<td></td>
	<td align="center"><input class="submit" class="submit" type="button" value="Pay By Credit Card" id="submit1" name="submit1" onClick="send();"></td>
	<td></td>
  </tr>
  <tr>
	<td align="center" colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr>
	<td align="center" colspan="<%=colSpan%>"><b>An invoice you can print for your records will<br>be displayed when the order is complete.</b></td>
  </tr>
  <tr>
	<td align="center" colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr>
	<td align="center" colspan="<%=colSpan%>"><%=application("companyName")%> does not keep a record of your credit card information.</td>
  </tr>
  <tr>
	<td align="center" colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr>
	<td align="center" colspan="<%=colSpan%>"><img src="../images/system/icon_lock.gif" align="left" WIDTH="18" HEIGHT="18">Look for the 'Lock' icon in the bottom right corner of your browser window.<br>If the lock is closed, and usually yellow, your credit card information<br>will be sent using a Secure connection.</td>
  </tr>
  <tr>
	<td align="center" colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->

</form>

</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

<img src='../images/spacer.gif' width='1' height='400'>

</body>
</html>
<%
end if
%>
