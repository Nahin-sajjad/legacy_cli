<%
'	4/30/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 2.0 5/10/2006
'	accountTypeCount, accountTypeLowerBound, accountTypeExclude set in ssi/functions_leads.asp

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_leads.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "lead"
	frameName = "leads"
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Leads"
	emailLink = "Email address"

	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	eCode = Request.QueryString("eCode")	
	ID = Request.QueryString("ID")
	if ID = "" or not isNumeric(ID) then Response.Redirect( frameName & ".asp?msgCode=1&search=hold")

	if ID > 0 then
		if eCode = "" then ' no validation error - first time to page - set fields from db
			SQL = "SELECT account.activeRecord, account.dateAdded, account.accountType, account.firstName, account.lastName, account.email, account.password, account.acceptOffers, accountInfo.billAdd, accountInfo.billAdd2, accountInfo.billCity, accountInfo.billState, accountInfo.billZip, accountInfo.billCountry, accountInfo.workPhone, accountInfo.phoneNum, accountInfo.faxNum, accountInfo.howLearnedAbout FROM (account LEFT JOIN accountInfo ON account.ID=accountInfo.ID) WHERE account.ID=" & ID
			rsDB.Open SQL, recordsConn, 0, 1
			if rsDB.BOF and rsDB.EOF then ' no records found
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect(frameName & ".asp?msgCode=0&search=hold")
			end if
		
			activeRecord = CBool(rsDB("activeRecord"))
			dateAdded = rsDB("dateAdded")
			if not isDate(dateAdded) then dateAdded = date()

			accountType = rsDB("accountType")
			if accountType < accountTypeLowerBound then ' Editing this account type not allowed through leads system
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect(frameName & ".asp?msgCode=6&search=hold")
			end if
		
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			email = rsDB("email")
			password = rsDB("password")
			acceptOffers = rsDB("acceptOffers")
	
			workPhone = rsDB("workPhone")
			phoneNum = rsDB("phoneNum")
		'	bestCallTime = rsDB("bestCallTime")
			faxNum = rsDB("faxNum")
			howLearnedAbout = rsDB("howLearnedAbout")
			
			billAdd = rsDB("billAdd")
			billAdd2 = rsDB("billAdd2")
			billCity = rsDB("billCity")
			billState = rsDB("billState")
			billZip = rsDB("billZip")
			billCountry = rsDB("billCountry") ' country code
			
			rsDB.close

'			accountNotes stored in their own table
			accountNotes = getAccountNotes(ID) ' ssi/functions_extras

		end if ' if eCode = ""
		
		if firstName = "" then firstName = Request.Form("firstName")
		if lastName = "" then lastName = Request.Form("lastName")
		accountName = firstName & " " & lastName
		
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<font class='fontMed'><b>Editing " & pageSingle & " #" & ID & "</font></b>"
		pageInfo = pageInfo & "<font class='fontMed'><b>, " & accountName & "</b></font>"
		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		pageInfoFollowUpHtml = "<br><img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18'>&nbsp;<a href='follow_up_edit.asp?ID=" & ID & "' class='linkMed'>View follow up information for this lead</a>"
					
		else ' ID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<font class='fontMed'><b>Adding a new " & pageSingle & "</font></b>"
			if eCode = "" then ' set defaults
				dateAdded = date()
				activeRecord = true
				accountType = -1 ' accountTypeLowerBound
				acceptOffers = true
				password = ""'"password"
				billCountry  = application("domesticShipCode")
				accountName = ""
			end if ' if eCode = ""
	end if ' ID > 0
	
	pageInfoSaveHtml = "<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"
	
'	formatName = true
	onLoad = "document.editForm.accountType.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		eCodeInfo = Request.Form("eCodeInfo")
		dateAdded = Request.Form("dateAdded")
		activeRecord = Request.Form("activeRecord")
				
		accountType = Request.Form("accountType")
		firstName = Request.Form("firstName")
		lastName = Request.Form("lastName")
		email = Request.Form("email")
		password = Request.Form("password")
		acceptOffers = Request.Form("acceptOffers")
			
		workPhone = Request.Form("workPhone")
		phoneNum = Request.Form("phoneNum")
	'	bestCallTime = Request.Form("bestCallTime")
		faxNum = Request.Form("faxNum")
		howLearnedAbout = Request.Form("howLearnedAbout")
		
		billAdd = Request.Form("billAdd")
		billAdd2 = Request.Form("billAdd2")
		billCity = Request.Form("billCity")
		billState = Request.Form("billState")
		billZip = Request.Form("billZip")
		billCountry = Request.Form("billCountry") ' country code
		
		accountNotes = Request.Form("accountNotes") ' user comments
				
'		Validation error codes
		dim msgText(9) ' multiple message system : max of 9 codes allowed
		msgText(0) = "Please enter a company name for this " & pageSingle & "."
		msgText(1) = "Please enter your first name."
		msgText(2) = "Please enter your last name."
		msgText(3) = "Please enter a valid email address."
		msgText(4) = "Please enter six to twenty characters for a password."
		msgText(5) = "That password is not acceptable, please choose another"' taken
		msgText(6) = "Please tell us how you learned about the " & application("companyName") & " website."
		msgText(7) = "Please select an appropriate account type."
		msgText(8) = "The comments text you entered is " & eCodeInfo & " characters long.<br>Please limit it to 250 characters."
		
		select case (right(eCode,1))
			case 0
				onLoad = "document.editForm.companyName.focus();"
			case 1
				onLoad = "document.editForm.firstName.focus();"
			case 2
				onLoad = "document.editForm.lastName.focus();"
			case 3
				onLoad = "document.editForm.email.focus();"
			case 4,5
				onLoad = "document.editForm.password.focus();"
			case 6
				onLoad = "document.editForm.howLearnedAbout.focus();"
			case 7
				onLoad = "document.editForm.accountType.focus();"
			case 8
				onLoad = "document.editForm.accountNotes.focus();"
		end select
	end if
	
	if not isNull(email) and email <> "" then emailLink = "<a href='mailto:" & email  & "?subject=" & Application("companyName") & "' class='formFieldLink'>" & emailLink & "</a>"
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="javascript">
<!--
	function send() {
		if (validate()) { document.editForm.submit(); }  // Submit form
	    return;
		}// send

	function validate() {
		form = document.editForm;
		
		// accountNotes
		var accountNotes = (form.accountNotes.value)
		if ( accountNotes.length > 250 ) {
			alert("The account notes text you entered is " + accountNotes.length + " characters long.  Please limit it to 250 characters.");
			form.accountNotes.focus();
			form.accountNotes.select();
			return (false);
			}
			
		return true;
		}// validate
				
	function deleteRecord() {
		if (confirm("You are about to delete this <%=pageSingle%> and the action is permanent. Do you wish to proceed?")) {
			document.deleteForm.submit();
			}
		}// deleteRecord()
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 180px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 180px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 280px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='<%=tableWidth-455%>'><img src='../images/spacer.gif' width='<%=tableWidth-455%>' height='1'></td>
	<td width='230'><img src='../images/spacer.gif' width='230' height='1'></td>
	<td width='225'><img src='../images/spacer.gif' width='225' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfo%><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><br><%=pageInfoFollowUpHtml%><br>&nbsp;</td>
  </tr>
  
	<form method="post" action="<%=frameName%>_update.asp?ID=<%=ID%>" name="editForm" id="editForm">
	<input type="hidden" name="dateAdded" value="<%=dateAdded%>">
<%
	call displayValidationMsg(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp

	if ID = 0  then ' new lead - display accountType drop down select menu
%>
		<tr class='formField'>
			<td height='22'>&nbsp;Account type:&nbsp;<font class='formFieldReq'>*</font></td>
			<td colspan='<%=colSpan-1%>'><%call showAccountTypes("accountType", accountType,true)%><%=accountTypeIcon%>&nbsp;&nbsp;&nbsp;<font class='formFieldReq'><small>* Required fields</small></font></td>
		</tr>
<%
		else ' accountType selected - Just display
%>
			<tr class='formField'>
				<td height='22'>&nbsp;Account type:&nbsp;</td>
				<td colspan='<%=colSpan-1%>'><b><%=getAccountTypeText(accountType)%></b><%=accountTypeIcon%></td>
			</tr>
			<input type="hidden" name="accountType" value="<%=accountType%>">
<%
	end if
%>
  <tr class='formField'>
    <td height='22'>&nbsp;First name:&nbsp;<font class='formFieldReq'>*</font></td>
    <td colspan='<%=colSpan-1%>'><input type='text' class='editFormTextFormat' size='30' name='firstName' value='<%=firstName%>' maxlength='30'></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Last name:&nbsp;<font class='formFieldReq'>*</font></td>
	<td colspan='<%=colSpan-1%>'><input type='text' class='editFormTextFormat' size='30' maxlength='30' name='lastName' value="<%=lastName%>" maxlength='30'></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;<%=emailLink%>:&nbsp;<font class='formFieldReq'>*</font></td>
    <td colspan='<%=colSpan-1%>'><input type='text' class='editFormTextFormat' size='30' maxlength='50' name='email' value='<%=email%>'></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Password:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><input type='text' class='editFormTextFormat' size='30' name='password' value='<%=password%>'></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Home phone #:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><input type='text' class='editFormTextFormat' size='30' maxlength='30' name='phoneNum' value='<%=phoneNum%>'></td>
  </tr><!--
  <tr class='formField'>
	<td height='22'>&nbsp;Best time to call:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><select name='bestCallTime' class='editFormSelectFieldFormat'>
	  <option value=''>- Select a time</option>
	  <option value='Morning' <%if bestCallTime="Morning" then Response.Write(" selected")%>>Morning</option>
	  <option value='Lunchtime' <%if bestCallTime="Lunchtime" then Response.Write(" selected")%>>Lunchtime</option>
	  <option value='Afternoon' <%if bestCallTime="Afternoon" then Response.Write(" selected")%>>Afternoon</option>
	  <option value='5:00 PM' <%if bestCallTime="5:00 PM" then Response.Write(" selected")%>>5:00 PM</option>
	  <option value='7:00 - 9:00 PM' <%if bestCallTime="7:00 - 9:00 PM" then Response.Write(" selected")%>>7:00 - 9:00 PM</option>
	</select></td>
  </tr>-->
  <tr class='formField'>
    <td height='22'>&nbsp;Fax number:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><input type='text' class='editFormTextFormat' size='30' maxlength='30' name='faxNum' value='<%=faxNum%>'></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Email specials:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><input type='checkbox' name='acceptOffers' value='true'<%if acceptOffers then Response.Write(" checked")%>>&nbsp;Yes, I accept email specials</td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Found by:&nbsp;<font class='formFieldReq'>*</font></td>
    <td colspan='<%=colSpan-1%>'><%Call showLearnedAbout(howLearnedAbout,ID)'  ../ssi/functions_extras%></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Comments:&nbsp;</td><!-- text : 250 -->
    <td colspan='<%=colSpan-1%>'><textarea name='accountNotes' class='editFormTextAreaFormat' rows='6' cols='24' wrap='virtual'><%=accountNotes%></textarea></td>
  </tr>
<%
	if activeRecord then
		Response.Write("<input type='hidden' name='activeRecord' value='true'>")
		else
%>
			<tr class='formField'>
			  <td height='22'>&nbsp;<font color='#990000'>In-active <%=pageSingle%>:</font>&nbsp;</td>
			  <td colspan='<%=colspan-1%>'><input type='checkbox' name='activeRecord' value='true' <%if activeRecord then Response.Write(" checked")%>> Yes, re-activate this <%=pageSingle%></td>
			</tr>
<%
	end if
%>
  <tr>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width="10" height="10"></td>
  </tr>
  <tr class='heading1'>
    <td colspan='<%=colSpan-1%>' height='26'><font class='fontHeading'><%=pageInfoExitHtml%></font></td>
    <td align='right'><%=pageInfoSaveHtml%></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='<%=tableWidth-455%>'><img src='../images/spacer.gif' width='<%=tableWidth-455%>' height='1'></td>
	<td width='230'><img src='../images/spacer.gif' width='230' height='1'></td>
	<td width='225'><img src='../images/spacer.gif' width='225' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>' height='26'>Address information</td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width="10" height="10"></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Address:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><input type='text' class='editFormTextFormat' size='30' maxlength='50' name='billAdd' value='<%=billAdd%>'></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Address2:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><input type='text' class='editFormTextFormat' size='30' maxlength='50' name='billAdd2' value='<%=billAdd2%>'></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;City:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><input type='text' class='editFormTextFormat' size='30' maxlength='30' name='billCity' value='<%=billCity%>'></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;State:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><% call showStates("billState",billState)	%></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Zip code:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><input type='text' class='editFormTextFormat' size='20' maxlength='20' name='billZip' value='<%=billZip%>'></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Country:&nbsp;</td>
    <td><% call showCountries("billCountry",billCountry)	%></td>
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
  <p><div align='center'><center><input type='submit' class='submit' value='Save Information' id='submit1' name='submit1'></center></div></p>
</noscript>

</form>

<form method='post' action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type='hidden' name='box1' value='<%=ID%>'>
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
<%
	set rsDB = Nothing
%>
