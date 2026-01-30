<%
'	ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")

'	+++++	formatS will display a value and the singular or plural text supplied
'	From ssi/functions_formatting
	function formatS(subValue,subSingular,subPlural) ' "month","months") ' v2 6/29/5
		if subValue = "" or isNull(subValue) or not isNumeric(subValue) then subValue = 0
		if subValue = 1 then
			
			formatS = formatNumber(subValue,0,-1,0,-1) & " " & subSingular ' v2 6/29/5
			else
				formatS = formatNumber(subValue,0,-1,0,-1) & " " & subPlural ' v2 6/29/5
		end if
	end function
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "customer"
	frameName = "customers"
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Customer Management"
	emailLink = "Email address"
		
	eCode = Request.QueryString("eCode")
	ID = Request.QueryString("ID")
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
		
	Set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	if ID > 0 then ' existing record
		accountType = 1 ' default
		if eCode = "" then ' no validation error - first time to page - set fields from db
'			+++++	Begin account variable retreival: 9/21/5
			SQL = "SELECT account.*, accountInfo.* FROM (records.account INNER JOIN records.accountInfo ON account.ID=accountInfo.ID) WHERE (accountType=1 or accountType=2) AND account.ID=" & ID ' customers only
			rsDB.Open SQL, recordsConn, 0,1
			if rsDB.BOF and rsDB.EOF then ' no account found
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect( frameName & ".asp?msgCode=0&search=hold")
			end if
			
			activeRecord = CBool(rsDB("activeRecord"))
			dateAdded = rsDB("dateAdded")
'			if not isDate(dateAdded) then dateAdded = date()
				
			accountType = rsDB("accountType")
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			
			email = rsDB("email")
			password = rsDB("password")
			acceptOffers = rsDB("acceptOffers")
	'		acceptNotices = rsDB("acceptNotices") ' automated emails
			howLearnedAbout = rsDB("howLearnedAbout")
				
			phoneNum = rsDB("phoneNum")
	'		phoneNumCell = rsDB("phoneNumCell")
			faxNum = rsDB("faxNum")
			termsID = rsDB("termsID")
				
			billAdd = rsDB("billAdd")
			billAdd2 = rsDB("billAdd2")
			billCity = rsDB("billCity")
			billState = rsDB("billState")
			billZip = rsDB("billZip")
			billCountry = rsDB("billCountry") ' country code
				
			sameShip = rsDB("sameShip")
			companyName = rsDB("companyName")
			shipName = rsDB("shipName")
				
			shipAdd = rsDB("shipAdd")
			shipAdd2 = rsDB("shipAdd2")
			shipCity = rsDB("shipCity")
			shipState = rsDB("shipState")
			shipZip = rsDB("shipZip")
			shipCountry = rsDB("billCountry") ' country code
			rsDB.close
			
			if accountType <> 1 then Response.Redirect("leaders_edit.asp?ID=" & ID)
			
'			accountNotes stored in their own table
			accountNotes = getAccountNotes(ID) ' ssi/functions_extras
		
'			+++++	End account variable retreival

		end if ' if eCode = ""

		if firstName = "" then firstName = Request.Form("firstName")
		if lastName = "" then lastName = Request.Form("lastName")
		accountName = firstName & " " & lastName
		
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<b><font class='fontMed'>Editing " & pageSingle & " #" & ID & "</font></b>"
		pageInfo = pageInfo & "<font class='fontMed'><b>, " & accountName & "</b></font>"
		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
	'	pageInfoNewOrderHtml = "<img src='../images/system/icon_system_orders_new.gif' width='18' height='18' border='0'></a>&nbsp;<a href='orders_edit.asp?orderID=0&ID=" & ID & "' class='linkMed'>Add new order</a>"
		pageInfoNewOrderHtml = "<a href='orders_edit.asp?orderID=0&ID=" & ID & "' class='tableHeadingLink'>Add New Order&nbsp;<img src='../images/system/icon_system_orders_new.gif' width='18' height='18' border='0'></a>"
		
		else ' ID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b><font class='fontMed'>Adding a new " & pageSingle & "</font></b>"
			if eCode = "" then ' set defaults
				dateAdded = date()
				activeRecord = true
				acceptOffers = true
		'		acceptNotices = true
				billCountry  = application("domesticShipCode")
				shipCountry  = application("domesticShipCode")
				accountName = ""
				sameShip = false
			end if ' if eCode = ""
	end if ' ID > 0
	
	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"
	
	onLoad = "document.editForm.firstName.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		eCodeInfo = Request.Form("eCodeInfo")
		activeRecord = Request.Form("activeRecord")
		dateAdded = Request.Form("dateAdded")
	
		firstName = Request.Form("firstName")
		lastName = Request.Form("lastName")
		email = Request.Form("email")
		password = Request.Form("password")
		acceptOffers = Request.Form("acceptOffers")
	'	acceptNotices = Request.Form("acceptNotices")
		howLearnedAbout = Request.Form("howLearnedAbout")

		phoneNum = Request.Form("phoneNum")
	'	phoneNumCell = Request.Form("phoneNumCell")
		faxNum = Request.Form("faxNum")
		termsID = Request.Form("termsID")
		
		billAdd = Request.Form("billAdd")
		billAdd2 = Request.Form("billAdd2")
		billCity = Request.Form("billCity")
		billState = Request.Form("billState")
		billZip = Request.Form("billZip")
		billCountry = Request.Form("billCountry") ' country code
			
		sameShip = Request.Form("sameShip")
		companyName = Request.Form("companyName")
		shipName = Request.Form("shipName")
			
		shipAdd = Request.Form("shipAdd")
		shipAdd2 = Request.Form("shipAdd2")
		shipCity = Request.Form("shipCity")
		shipState = Request.Form("shipState")
		shipZip = Request.Form("shipZip")
		shipCountry = Request.Form("billCountry") ' country code
		
		accountNotes = Request.Form("accountNotes")
		
'		Validation error codes
		dim msgText(9)' multiple message system : max of 9 codes allowed
		msgText(1) = "Please enter your first name."
		msgText(2) = "Please enter your last name."
		msgText(3) = "Please enter a valid email address."
		msgText(4) = "Please enter six to twenty characters for a password."
		msgText(5) = "That password is not acceptable, please choose another"' taken
		msgText(7) = "There is already a centers folder on the website."' taken
		msgText(8) = "The comments text you entered is " & eCodeInfo & " characters long.<br>Please limit it to 250 characters."
		msgText(9) = "Please tell us how you learned about the " & application("companyName") & " website."
		
		select case (right(eCode,1))
			case 1
				onLoad = "document.editForm.firstName.focus();document.editForm.firstName.select();"
			case 2
				onLoad = "document.editForm.lastName.focus();"
			case 3
				onLoad = "document.editForm.email.focus();"
			case 4,5
				onLoad = "document.editForm.password.focus();"
			case 8
				onLoad = "document.editForm.accountNotes.focus();"
			case 9
				onLoad = "document.editForm.howLearnedAbout.focus();"
		end select

	end if
	
	if not isNull(email) and email <> "" then emailLink = "<a href='mailto:" & email  & "?subject=" & Application("companyName") & "' class='linkMed'>" & emailLink & "</a>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="javascript">
<!--
	function send() {
		if (validate()) { document.editForm.submit(); }  // Submit form
	    return;
		} // send
	
	function validate() {
		form = document.editForm;
		// accountNotes
		var accountNotes = (form.accountNotes.value)
		if ( accountNotes.length > 250 ) {
			alert("The comments text you entered is " + accountNotes.length + " characters long.  Please limit it to 250 characters.");
			form.accountNotes.focus();
			form.accountNotes.select();
			return (false);
			}
			
		return true;
		}// validate
			
	function setShipping() {// fill in shipping info with billing info
		var form = document.editForm;
		form.shipName.value = form.firstName.value + " " + form.lastName.value;
		form.shipAdd.value = form.billAdd.value;
		form.shipAdd2.value = form.billAdd2.value;
		form.shipCity.value = form.billCity.value;
		form.shipState.value = form.billState.value;
		form.shipZip.value = form.billZip.value;
		form.shipCountry.value = form.billCountry.value;
		}

	function clearShipping() {// clear shipping info
		var form = document.editForm;
		form.shipName.value = "";
		form.shipAdd.value = "";
		form.shipAdd2.value = "";
		form.shipCity.value = "";
		form.shipState.value = "";
		form.shipZip.value = "";
		form.shipCountry.value = <%=application("domesticShipCode")%>
		}
				
	function deleteRecord() {
		if (confirm("You are about to delete this <%=pageSingle%> and the action is permanent. Do you wish to proceed?")) {
			document.deleteForm.submit();
			}
		}// deleteRecord()
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 180px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 180px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 180px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='<%=tableWidth-230-235%>'><img src='../images/spacer.gif' width='<%=tableWidth-230-235%>' height='1'></td>
	<td width='230'><img src='../images/spacer.gif' width='230' height='1'></td>
	<td width='235'><img src='../images/spacer.gif' width='235' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfo%><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><br>&nbsp;</td>
  </tr>
  
<form method='post' action='<%=frameName%>_update.asp?ID=<%=ID%>' id='editForm' name='editForm'>
<input type='hidden' name='dateAdded' value="<%=dateAdded%>">
<input type='hidden' name='task' value="<%=task%>">
<%
	call displayValidationMsg(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
%>
  <tr>
	<td colspan='<%=colSpan-1%>' valign='top'><!-- left side column -->
	<table class='formField' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth-235%>'>
	  <tr>
		<td width='<%=tableWidth-230-235%>'><img src='../images/spacer.gif' width='<%=tableWidth-230-235%>' height='1'></td>
		<td width='230'><img src='../images/spacer.gif' width='230' height='1'></td>
	  </tr>
  <tr>
    <td align='center'><font class='formFieldReq'><small>* Required fields<small></font>&nbsp;</td>
    <td>Account created <%=dateAdded%></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;First name:&nbsp;<font class='formFieldReq'>*</font></td>
    <td><input type='text' class='editFormTextFormat' size='30' name='firstName' value='<%=firstName%>' maxlength='30'></td>
  </tr>
  <tr>
	<td height='22'>&nbsp;Last name:&nbsp;<font class='formFieldReq'>*</font></td>
	<td><input type="text" class='editFormTextFormat' size="30" maxlength='30' name="lastName" value="<%=lastName%>" maxlength="30"></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;<%=emailLink%>:&nbsp;<font class='formFieldReq'>*</font></td>
    <td><input type='text' class='editFormTextFormat' size='30' maxlength='50' name='email' value='<%=email%>'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Password:&nbsp;<font class='formFieldReq'>*</font></td>
    <td><input type='text' class='editFormTextFormat' size='30' name='password' value='<%=password%>'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Phone number:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='30' maxlength='30' name='phoneNum' value='<%=phoneNum%>'></td>
  </tr><!--
  <tr>
    <td height='22'>&nbsp;Cell number:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='30' maxlength='30' name='phoneNumCell' value='<%=phoneNumCell%>'></td>
  </tr>-->
  <tr>
    <td height='22'>&nbsp;Fax number:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='30' maxlength='30' name='faxNum' value='<%=faxNum%>'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Terms:&nbsp;</td>
    <td><select class='editFormSelectFieldFormat' name="termsID" size="1">
	<option value="">- No terms</option>
<%
	    SQL = "SELECT terms.termsID, terms.terms FROM terms ORDER BY terms"
		rsDB.Open SQL, recordsConn, 0,1
	    while not rsDB.EOF
			Response.Write("<option value='" & rsDB("termsID") & "'" )
			If termsID = rsDB("termsID") then Response.Write(" selected") end if
			Response.Write(">" & rsDB("terms") & "</option>" & chr(10))
			rsDB.MoveNext
		wend
		rsDB.Close
		
%>
	</select>
	</td>
  </tr>
  <tr>
    <td colspan='2'><img src='../images/spacer.gif' width='10' height='20'></td>
  </tr>
<%
	if activeRecord then
		Response.Write("<input type='hidden' name='activeRecord' value='true'>" & chr(10))
		Response.Write("<tr><td colspan='2'></td></tr>" & chr(10))
		else
%>
			<tr>
			  <td height='22'><font color='#990000'>&nbsp;In-active <%=pageSingle%>:</font>&nbsp;</td>
			  <td colspan='2'><input type='checkbox' name='activeRecord' value='true' <%if activeRecord then Response.Write(" checked")%>> Yes, re-activate this <%=pageSingle%></td>
			</tr>
<%
	end if
%>
  <tr>
	<td height='22'>&nbsp;Email specials:&nbsp;</td>
    <td colspan='1'><input type='checkbox' name='acceptOffers' value='true'<%if acceptOffers then Response.Write(" checked")%>>&nbsp;Yes, accepts email offers</td>
  </tr>
  <tr>
	<td height='22'>&nbsp;Found by:&nbsp;<font class='formFieldReq'>*</font></td>
    <td colspan='1'><%Call showLearnedAbout(howLearnedAbout,ID)'  ../ssi/functions_extras%></td>
  </tr><!--
  <tr>
	<td height='22'>&nbsp;Automatic notices:&nbsp;</td>
    <td><input type='checkbox' name='acceptNotices' value='true'<%if acceptNotices then Response.Write(" checked")%>>&nbsp;Yes, accept website notices</td>
  </tr>-->
  <tr>
    <td colspan='2'><img src='../images/spacer.gif' width='10' height='20'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Address:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='50' name='billAdd' value='<%=billAdd%>'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Address2:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='50' name='billAdd2' value='<%=billAdd2%>'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;City:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='30' name='billCity' value='<%=billCity%>'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;State:&nbsp;</td>
    <td><% call showStates("billState",billState)	%></td>
  </tr> 
  <tr>
    <td height='22'>&nbsp;Zip code:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='20' name='billZip' value='<%=billZip%>'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Country:&nbsp;</td>
    <td><% call showCountries("billCountry",billCountry)	%></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Ship orders to this<br>&nbsp;address also?</td>
    <td><input type="radio" name="sameShip" value="true" <%if sameShip then Response.Write(" checked")%> onClick="setShipping()">Yes&nbsp;
    &nbsp;<input type="radio" name="sameShip" value="false" <%if not sameShip then Response.Write(" checked")%> onClick="clearShipping()">No</td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Company name:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='50' name='companyName' value='<%=companyName%>'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Ship to name:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='50' name='shipName' value='<%=shipName%>'></td>
  </tr>
  
  <tr>
    <td height='22'>&nbsp;Ship address:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='50' name='shipAdd' value='<%=shipAdd%>'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Ship address2:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='50' name='shipAdd2' value='<%=shipAdd2%>'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Ship city:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='30' name='shipCity' value='<%=shipCity%>'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Ship state:&nbsp;</td>
    <td><% call showStates("shipState",shipState)	%></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Ship zip code:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='20' name='shipZip' value='<%=shipZip%>'></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Ship country:&nbsp;</td>
    <td><% call showCountries("shipCountry",shipCountry)%></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Comments:&nbsp;</td><!-- text : 250 -->
    <td><textarea class='editFormTextAreaFormat' rows='6' name='accountNotes' cols='24' wrap='virtual'><%=accountNotes%></textarea></td>
  </tr>
	</table></td>
	<td valign='top'><!-- right side column --><!-- info table -->
<%
	oldColspan = colSpan
	colSpan = 8
%>
	<table class='tableFont' align='center' border='0' cellpadding='0' cellspacing='0' width='235'>
<!--  <tr>
		<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
		<td width='30'><img src='../images/spacer.gif' width='30' height='1'></td>
		<td width='65'><img src='../images/spacer.gif' width='65' height='1'></td>
		<td width='60'><img src='../images/spacer.gif' width='60' height='1'></td>
		<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
		<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
		<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
		<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
	  </tr>-->
<%
		if ID > 0 then ' list orders and utilities
%>
			<tr><!-- List Orders -->
			  <td colspan='2' height='20' class='tableHeading2'><a href='orders.asp?search=yes&searchField=ID&searchText=<%=ID%>' class='tableHeadingLink'><b>Order History</b></td>
			  <td colspan='<%=colSpan-2%>' class='tableHeading2' align='right'><%=pageInfoNewOrderHtml%></td>
			</tr>
<%
			SQL = "SELECT orders.orderID, orders.orderTypeID, orders.dateAdded, orders.shipDate, orders.datePaid, orders.dateCancelled, orders.invoiceTotal FROM orders WHERE ID = " & ID & " ORDER BY dateAdded DESC"
'			Response.Write("<br>SQL=" & SQL)
			subCount = 0
			itemCount = 0
			rsDB.CursorLocation = 3
			rsDB.Open SQL, recordsConn,1,1
			if not rsDB.BOF and not rsDB.EOF then
				subCount = rsDB.recordcount
				rowFormat = "tableFont"
				singleStyle = "style='background-color: #eeeeee;'"
				do while not rsDB.EOF
					subID = rsDB("orderID")
					
					subPreviewHtml = "<a href='orders_display.asp?orderID=" & subID & "' class='linkSmall'>"
					subPreviewIcon = subPreviewHtml & "<img src='../images/system/icon_system_orders_display.gif' width='14' height='14' border='0'></a>"
					
					subEditIcon = "<a href='orders_edit.asp?orderID=" & subID & "' class='linkSmall'><img src='../images/system/icon_system_orders_edit.gif' width='14' height='14' border='0'></a>"
					
					invoiceTotal = rsDB("invoiceTotal")
					invoiceTotalText = currencyTest(invoiceTotal)
					
					orderTypeID = rsDB("orderTypeID")
					if orderTypeID = 4 or orderTypeID = 6 or orderTypeID = 8 then invoiceTotalText = "<font color='#cc9933'>" & invoiceTotalText & "</font>"
					if orderTypeID = 2 then invoiceTotalText = "<font color='#aaaaaa'>" & invoiceTotalText & "</font>"

					paymentStatus = "&nbsp;"
				'	if isDate(rsDB("datePaid")) then paymentStatus = "&nbsp;<a href='javascript:doNothing();'><img src='../images/system/icon_dollar.gif' border='0' alt='This order was paid on " & rsDB("datePaid") & "'></a>"
					if isDate(rsDB("datePaid")) then paymentStatus = "<img src='../images/system/icon_dollar.gif' width='14' height='14' border='0' alt='Order paid " & rsDB("datePaid") & "'>"
					if isDate(rsDB("shipDate")) then subPreviewHtml = subPreviewHtml & "<font color='#999999'>"
					shipStatus = "&nbsp;"
				'	if isDate(rsDB("shipDate")) then shipStatus = "<a href='javascript:doNothing();'><img src='../images/system/icon_shipped.gif' width='13' height='12' border='0' alt='This order shipped on " & rsDB("shipDate") & "'></a>"
					if isDate(rsDB("shipDate")) then shipStatus = "<img src='../images/system/icon_shipped.gif' width='14' height='14' border='0' alt='Order shipped " & rsDB("shipDate") & "'>"
					cancelStatus = "<img src='../images/spacer.gif' width='14' height='14'>"
					if isDate(rsDB("dateCancelled")) then
				'		cancelStatus = "<a href='javascript:doNothing()'><img src='../images/system/icon_cancelled.gif' width='14' height='12' border='0' alt='This order was cancelled on " & rsDB("dateCancelled") & "'></a>"
						cancelStatus = "<img src='../images/system/icon_cancelled.gif' width='14' height='14' border='0' alt='Order cancelled " & rsDB("dateCancelled") & "'>"
						invoiceTotalText = "<strike>" & invoiceTotalText & "</strike>"
						else
							subTotal = subTotal + invoiceTotal
					end if
					
					Response.Write("<tr class='fontSmall' " & singleStyle & ">" & chr(10))
					Response.Write("<td height='20' colspan='1' style='border: #999999; border-style: solid; border-top-width: 0px; border-right-width: 0px; border-bottom-width: 0px; border-left-width: 1px;' align='right'>" & subPreviewHtml & "#" & subID & "</font></a></td>" & chr(10))
					Response.Write("<td align='right'>" & subPreviewHtml & rsDB("dateAdded") & "</font></a></td>" & chr(10))
					Response.Write("<td align='right'>" & subPreviewHtml & invoiceTotalText & "</font></a></td>" & chr(10))
					Response.Write("<td>" & subPreviewIcon & "</td>" & chr(10))
					Response.Write("<td>" & subEditIcon & "</td>" & chr(10))
					Response.Write("<td align='center'>" & paymentStatus & "</td>" & chr(10))
					Response.Write("<td align='center'>" & shipStatus & "</td>" & chr(10))
					Response.Write("<td align='center'>" & cancelStatus & "</td></tr>" & chr(10))
		
		'			Response.Write("<tr class='fontSmall' " & singleStyle & "><td colspan='2' style='border: #999999; border-style: solid; border-top-width: 0px; border-right-width: 0px; border-bottom-width: 0px; border-left-width: 1px;' align='right'>#<a href='orders_edit.asp?orderID=" & subID & "' class='linkSmall'>" & subID & "</a>" & subPreviewIcon & "</td>" & chr(10))
		'			Response.Write("<td align='right'>" & rsDB("dateAdded") & "</td>" & chr(10))
		'			Response.Write("<td align='right'>" & invoiceTotalText & "</td>" & chr(10))
		'			Response.Write("<td align='center'>" & paymentStatus & "</td>" & chr(10))
		'			Response.Write("<td align='center'>" & shipStatus & "</td>" & chr(10))
		'			Response.Write("<td align='center'>" & cancelStatus & "</td></tr>" & chr(10))
										
					itemCount = itemCount + 1
				'	if itemCount > 14 then
				'		Response.Write("<tr class='tableFont'><td align='center' colspan='" & colSpan & "'>There are " & subCount & " member(s) on file<br>for " & firstName & " " & lastName & ".<br><a href='directory.asp?search=yes&searchField=accountID&searchText=" & ID & "' class='linkSmall'>View all members</a></td></tr>" & chr(10))
				'		exit do
				'	end if
						
					if rowFormat = "tableFont" then
						rowFormat = "tableFont2"
						singleStyle = "style='background-color: #ffffff;'"
						else
							rowFormat = "tableFont"
							singleStyle = "style='background-color: #eeeeee;'"
					end if
			
					rsDB.MoveNext
				loop
				else ' no orders on file
					Response.Write("<tr><td colspan='" & colSpan & "'>No orders are on file</td></tr>" & chr(10))
			end if
			rsDB.Close
			
			if subCount > 0 then
				Response.Write("<tr class='fontSmall'><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='235' height='2'></td></tr>")
				Response.Write("<tr class='fontSmall'><td colspan='" & colSpan & "'><font color='#663300'>" & formatS(subCount,"order is","orders are") & " on file. Orders total:&nbsp;" & currencyTest(subTotal) & "</td>" & chr(10))
			end if
			
'			Spacer
			Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer.gif' width='10' height='10'></td></tr>" & chr(10))
%>
			</table>
			
			<table class='tableFont' align='center' border='0' cellpadding='0' cellspacing='0' width='235'>
			<tr>
			  <td colspan='<%=colSpan%>' height='20' class='tableHeading2'>&nbsp;<b>Utilities</b></td><!--<br><img src='../images/spacer_h1.gif' width='235' height='2'>-->
			</tr><!--
			<tr>
			  <td valign='top'><img src='../images/nav_dot_td.gif' width='10' height='18'>&nbsp;</td>
			  <td colspan='<%=colSpan-1%>'><a href='../<%=application("emailerFolder")%>/emailer_create.asp?newEmail=true&templateType=html&custom=proform&ID=<%=ID%>' class='formFieldLink'>Create Pro-Form welcome email</a><br>
			  <font class='fontSmall'>Email <%=firstName%> instructions for receiving their Pro-Form discount including username and password login codes.<br>&nbsp;</font></td>
			</tr>-->
<%
		end if ' ID > 0
		colSpan = oldColSpan
		set rsDB = Nothing
%>
	</table>
	</td>
  </tr>
  <tr>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width="10" height="10"></td>
  </tr>
  <tr class='heading1'>
    <td colspan='<%=colSpan-1%>' height='26'><font class='fontHeading'><%=pageInfoExitHtml%></font></td>
    <td align='right'><%=pageInfoSaveHtml%></td>
  </tr>
</table>
</center></div>

<noscript>
  <p><div align='center'><center><input type='submit' value='Save Information' id='submit1' name='submit1'></center></div></p>
</noscript>

</form>

<form method='post' action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type='hidden' name='box1' value='<%=ID%>'>
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
