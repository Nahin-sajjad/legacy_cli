<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("adminAccess") then Response.Redirect("recent.asp")
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
'	if not session("passAccess") then Response.Redirect("login.asp?task=logout")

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

<!--#include virtual='/ssi/toolTipCode.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "group leader"
	frameName = "leaders"
	tableWidth = 730
	colSpan = 4
	
	pageTitle = "Group Leader Management"
	pageTypeText = "Group Leader"

	emailLink = "Email address"
	
	eCode = Request.QueryString("eCode")
	ID = Request.QueryString("ID")
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	
	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	if ID > 0 then ' existing record
		if eCode = "" then ' no validation error - first time to page - set fields from db
			accountType = 2 ' default
			SQL = "SELECT account.*, accountInfo.*, groupInfo.orderTypeID, groupInfo.acceptSubs FROM (account INNER JOIN accountInfo ON account.ID=accountInfo.ID) LEFT JOIN groupInfo ON account.ID = groupInfo.ID WHERE (accountType=1 or accountType=2) AND account.ID=" & ID
			rsDB.Open SQL, recordsConn, 0,1
			if not rsDB.BOF and not rsDB.EOF then ' record found
				activeRecord = rsDB("activeRecord")
				dateAdded = rsDB("dateAdded")
				if not isDate(dateAdded) then dateAdded = date()
				
				accountLockout = rsDB("lockout")
				accountType = rsDB("accountType")
				firstName = rsDB("firstName")
				lastName = rsDB("lastName")
				
				email = rsDB("email")
				password = rsDB("password")
				acceptOffers = rsDB("acceptOffers")
				acceptNotices = rsDB("acceptNotices") ' automated group summary email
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
				
'				groupInfo table fields
				acceptSubs = rsDB("acceptSubs") ' ASI specific ' automated notify leader when participant uses an asi
				orderTypeID = rsDB("orderTypeID") ' ASI specific
		
			end if
			rsDB.close
			
			if accountType <> 2 then Response.Redirect("customers_edit.asp?ID=" & ID)
			
'			accountNotes stored in their own table
			accountNotes = getAccountNotes(ID) ' ssi/functions_extras
		end if ' if eCode = ""

		if firstName = "" then firstName = Request.Form("firstName")
		if lastName = "" then lastName = Request.Form("lastName")
		if not activeRecord then activeRecord = Request.Form("activeRecord")
		accountName = firstName & " " & lastName
		if not activeRecord then accountName = "<strike>" & accountName & "</strike>"
	
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<font class='fontMed'><b>Editing " & pageSingle & " #" & ID & "</font></b>"
		pageInfo = pageInfo & "<font class='fontMed'><b>, " & accountName & "</b></font>"
		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		pageInfoNewOrderHtml = "<a href='orders_edit.asp?orderID=0&ID=" & ID & "' class='tableHeadingLink'>Add New Order&nbsp;<img src='../images/system/icon_system_orders_new.gif' width='18' height='18' border='0'></a>"
		pageInfoNewGroupHtml = "<a href='log_edit.asp?logID=0&ID=" & ID & "' class='tableHeadingLink'>Add New Group&nbsp;<img src='../images/system/icon_system_log_new.gif' width='18' height='18' border='0'></a>"
		asiIntranetLink = "<a href='../" & application("cartFolder") & "/group_menu.asp?gc=" & getGroupCodefromMemberID(ID) & "' class='linkMed'><img src='../images/system/icon_system_intranet.gif' border='0' width='18' height='18'>&nbsp;Resource Center Intranet</a>"
		asiIntranetLink = asiIntranetLink & " &nbsp;<a href='../" & application("cartFolder") & "/group_menu.asp?task=full&gc=" & getGroupCodefromMemberID(ID) & "' class='linkMed'>(Framed)</a>"
		asiIntranetLink = asiIntranetLink & " &nbsp;<a href='../" & application("cartFolder") & "/group_menu.asp?task=full&gc=" & getGroupCodefromMemberID(ID) & "' class='linkMed' target='_parent'>(Full Screen)</a>"
		asiIntranetText = "View the Resource Center for this " & pageSingle & " as they do once they log in."
	
		else ' ID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b>Adding a new " & pageSingle & "</b>"
			if eCode = "" then ' first time to page, set defaults
				dateAdded = date()
				activeRecord = true
				acceptOffers = true
				acceptNotices = true
				billCountry  = application("domesticShipCode")
				shipCountry  = application("domesticShipCode")
				accountName = ""
				sameShip = false
				acceptSubs = true
				termsID = 3 ' 30 Days default
		'		if orderTypeID = 1 ' full price	
			end if ' if eCode = ""
	end if ' ID > 0
	
	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"
	
	onLoad = "document.editForm.firstName.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		eCodeInfo = Request.Form("eCodeInfo")

		accountLockout = Request.Form("accountLockout")
		activeRecord = Request.Form("activeRecord")
		dateAdded = Request.Form("dateAdded")
				
		accountType = Request.Form("accountType")
	
		firstName = Request.Form("firstName")
		lastName = Request.Form("lastName")
		email = Request.Form("email")
		password = Request.Form("password")
		acceptOffers = Request.Form("acceptOffers")
		acceptNotices = Request.Form("acceptNotices")
		howLearnedAbout = Request.Form("howLearnedAbout")

		phoneNum = Request.Form("phoneNum")
		phoneNumCell = Request.Form("phoneNumCell")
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
			
		shipAdd = Request.Form("shipAdd")
		shipAdd2 = Request.Form("shipAdd2")
		shipCity = Request.Form("shipCity")
		shipState = Request.Form("shipState")
		shipZip = Request.Form("shipZip")
		shipCountry = Request.Form("billCountry") ' country code
		
		accountNotes = Request.Form("accountNotes")
		
		acceptSubs = Request.Form("acceptSubs")
		orderTypeID = Request.Form("orderTypeID")
		
'		Validation error codes
		dim msgText(12) ' multiple message system : max of 9 codes allowed
		msgText(1) = "Please enter your first name."
		msgText(2) = "Please enter your last name."
		msgText(3) = "Please enter a valid email address."
		msgText(4) = "Please enter six to twenty characters for a password."
		msgText(5) = "That password is not acceptable, please choose another"' taken
		msgText(6) = "Please enter a valid mailbox username to be used for an email address."
		msgText(7) = "A mailbox already exists with the mailbox username you selected. Please choose another."
		msgText(8) = "The comments text you entered is " & eCodeInfo & " characters long.<br>Please limit it to 250 characters."
		msgText(9) = "Please tell us how you learned about the " & application("companyName") & " website."
		msgText(10) = "Please select the type of group leader."
		msgText(11) = "The group request has been assigned <font color='#009900'>successfully</font>." ' follow_up_edit.asp
		
		select case (eCode)
			case 1
				onLoad = "document.editForm.firstName.focus();document.editForm.firstName.select();"
			case 2
				onLoad = "document.editForm.lastName.focus();"
			case 3
				onLoad = "document.editForm.email.focus();"
			case 4,5
				onLoad = "document.editForm.password.focus();"
			case 6,7
				onLoad = "document.editForm.mailbox.focus();"
			case 8
				onLoad = "document.editForm.accountNotes.focus();"
			case 9
				onLoad = "document.editForm.howLearnedAbout.focus();"
			case 10
				onLoad = "document.editForm.orderTypeID.focus();"
		end select

	end if
	
	if isNull(orderTypeID) then orderTypeID = ""
	if not isNull(email) and email <> "" then emailLink = "<a href='mailto:" & email  & "?subject=" & Application("companyName") & "' class='formFieldLink'>" & emailLink & "</a>"
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="javascript">
<!--
	function noPage() {
		}
		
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
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; width: 180px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; width: 90px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; width: 180px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 180px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td><img src='../images/spacer.gif' width='<%=tableWidth-230-235%>' height='1'></td>
	<td width='230'><img src='../images/spacer.gif' width='230' height='1'></td>
	<td width='235'><img src='../images/spacer.gif' width='235' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfo%><br><%=asiIntranetLink%> <%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><%=viewAllHtml%><br>&nbsp;</td>
  </tr>
  
<form method='post' action='<%=frameName%>_update.asp?ID=<%=ID%>' id='editForm' name='editForm'>
<input type='hidden' name='dateAdded' value="<%=dateAdded%>">
<input type='hidden' name='task' value="<%=task%>">
<%
	call displayValidationMsg(eCode,true) ' false = multiMessage: ../ssi/functions_extras.asp
%>
  <tr>
  </tr>
  <tr>
  
	<td colspan='<%=colSpan-1%>' valign='top'><!-- left side column -->
	<table class='formField' border='0' cellspacing='0' cellpadding='0'>
  <tr>
  	<td rowspan="35" valign="top" style="width:350px;">
	<%
	if ID > 0 then ' show account security controls %>

    <div style="border:1px solid #cccccc; background-color:fff; color:#999; padding:8px; margin-bottom:10px; width:350px; margin-right:10px;">
    <h2 style="margin:0;">Account Security</h2>
    <p style="color:333;"><b>CLI STAFF:</b> This is a new section I (Michael Chiarchiaro) am developing.  Please ignore it for now.  If you have any questions, feel free to contact me. (1/11/2015)</p>
	<input type='checkbox' name='accountLockout' id='accountLockout' value='true' <%if accountLockout = true then Response.Write(" checked")%>> <label for="accountLockout" title="If there are too many failed login attempts on a particular account, it will be locked out.  This is done to prevent brute-force attacks.  When an account is locked out, the user is sent an email to the email address on file.  The email contains a link (valid for two hours) that will allow them to unlock their account.  Alternately, you may manually unlock the account for the user here (be sure to verify the identify of the user first).">Account Locked Out <img src="../images/silkiconset/information.png"></label>
	<p style="color:#666;">A new security update is being implemented to the Group Leader accounts.
    <ul>
    <li>In order to upgrade each account to conform to the new security standards, all group leaders will be forced to change their password the first time they login. Once they have changed their password, they will not have to change it again.</li>
    <li>Strong passwords will be enforced, and weak passwords will not be accepted.  Password strength requirements will be displayed to the user when they are prompted to choose a new password</li>
	<li>Passwords are no longer visible to the Admin.  An Admin <span style="text-decoration:underline;">should never</span> ask a user for his/her password.</li>
    <li>Passwords are encrypted in the database.  If a password is forgotten then the only way to obtain access to the account is to have the user perform a "Password Reset" via the <a href="https://assess.connectiveleadership.com/tools/account_secure_login.asp" target="_blank" class="linkSmall">Group Leader Login page</a>.</li>
    <li>If the email address assigned to their account is not available to the user anymore, you can update their email in the table below.  <b>Be sure to verify the identity of the user.</b></li></p>
    </div>

	<% 	end if ' end show account security controls    %>
    </td>
    <td align='center'><font class='formFieldReq'><small>* Required fields<small></font>&nbsp;</td>
    <td><span style="color:#666;">Account created <%=dateAdded%></span></td>
  </tr>
  <tr>
	<td align='right'>&nbsp;Researcher type:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
	<td colspan="<%=colspan-1%>"><%=getOrderType(orderTypeID,"menu")%></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;First name:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='30' name='firstName' value='<%=firstName%>' maxlength='30'></td>
  </tr>
  <tr>
	<td align='right'>&nbsp;Last name:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' size="30" maxlength='30' name="lastName" value="<%=lastName%>" maxlength="30"></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;User ID/<%=emailLink%>:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='30' maxlength='50' name='email' value='<%=email%>'></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;Password:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='30' name='password' value='<%=password%>'></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;Phone #:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='30' maxlength='30' name='phoneNum' value='<%=phoneNum%>'></td>
  </tr><!--
  <tr>
    <td height='22'>&nbsp;Cell #:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='30' maxlength='30' name='phoneNumCell' value='<%=phoneNumCell%>'></td>
  </tr>-->
  <tr>
    <td align='right'>&nbsp;Fax #:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='30' maxlength='30' name='faxNum' value='<%=faxNum%>'></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;Terms:&nbsp;</td>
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
		Response.Write("<tr><td colspan='1'></td></tr>" & chr(10))
		else
%>
			<tr>
			  <td align='right'>&nbsp;<font color='#990000'>In-active <%=pageSingle%>:</font>&nbsp;</td>
			  <td colspan='1'><input type='checkbox' name='activeRecord' value='true' <%if activeRecord then Response.Write(" checked")%>> Yes, re-activate this <%=pageSingle%></td>
			</tr>
<%
	end if
%>
  <tr>
	<td align='right'>&nbsp;Participant use:&nbsp;</td>
    <td><input type='checkbox' name='acceptSubs' value='true'<%if acceptSubs then Response.Write(" checked")%>>&nbsp;Yes, notify leader on use</td>
  </tr>
  <tr>
	<td align='right'>&nbsp;Email specials:&nbsp;</td>
    <td colspan='1'><input type='checkbox' name='acceptOffers' value='true'<%if acceptOffers then Response.Write(" checked")%>>&nbsp;Yes, accepts email offers</td>
  </tr>
  <tr>
	<td align='right'>&nbsp;Group status:&nbsp;</td>
    <td><input type='checkbox' name='acceptNotices' value='true'<%if acceptNotices then Response.Write(" checked")%>>&nbsp;Yes, email report weekly</td>
  </tr>
  <tr>
	<td align='right'>&nbsp;Found by:&nbsp;<font class='formFieldReq'>*</font></td>
    <td colspan='1'><%Call showLearnedAbout(howLearnedAbout,ID)'  ../ssi/functions_extras%></td>
  </tr>
  <tr>
  <tr>
    <td colspan='2'><img src='../images/spacer.gif' width='10' height='20'></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;Address:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='50' name='billAdd' value='<%=billAdd%>'></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;Address2:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='50' name='billAdd2' value='<%=billAdd2%>'></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;City:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='30' name='billCity' value='<%=billCity%>'></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;State:&nbsp;</td>
    <td><% call showStates("billState",billState)	%></td>
  </tr> 
  <tr>
    <td align='right'>&nbsp;Zip code:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='20' name='billZip' value='<%=billZip%>'></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;Country:&nbsp;</td>
    <td><% call showCountries("billCountry",billCountry)	%></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;Ship orders<br>to the same address?</td>
    <td><input type="radio" name="sameShip" value="true" <%if sameShip then Response.Write(" checked")%> onClick="setShipping()">Yes&nbsp;
    &nbsp;<input type="radio" name="sameShip" value="false" <%if not sameShip then Response.Write(" checked")%> onClick="clearShipping()">No</td>
  </tr>
  <tr>
    <td align='right'>&nbsp;Company name:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='50' name='companyName' value='<%=companyName%>'></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;Ship to name:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='50' name='shipName' value='<%=shipName%>'></td>
  </tr>
  
  <tr>
    <td align='right'>&nbsp;Ship address:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='50' name='shipAdd' value='<%=shipAdd%>'></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;Ship address2:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='50' name='shipAdd2' value='<%=shipAdd2%>'></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;Ship city:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='30' name='shipCity' value='<%=shipCity%>'></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;Ship state:&nbsp;</td>
    <td><% call showStates("shipState",shipState)	%></td>
  </tr> 
  <tr>
    <td align='right'>&nbsp;Ship zip code:&nbsp;</td>
    <td><input type='text' class='editFormTextFormat' size='20' maxlength='20' name='shipZip' value='<%=shipZip%>'></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;Ship country:&nbsp;</td>
    <td><% call showCountries("shipCountry",shipCountry)%></td>
  </tr>
  <tr>
    <td align='right'>&nbsp;Comments:&nbsp;</td><!-- text : 250 -->
    <td><textarea class='editFormTextAreaFormat' rows='6' name='accountNotes' cols='24' wrap='virtual'><%=accountNotes%></textarea></td>
  </tr>
	</table></td>
	<td valign='top'><!-- right side column --><!-- info table -->
<%
	oldColspan = colSpan
	colSpan = 6
%>
	<table class='tableFont' align='center' border='0' cellpadding='0' cellspacing='0' width='235'>
	  <tr>
		<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
		<td width='30'><img src='../images/spacer.gif' width='30' height='1'></td>
		<td width='125'><img src='../images/spacer.gif' width='125' height='1'></td>
		<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
		<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
		<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
	  </tr>
<%
		if ID > 0 then ' list groups, orders and utilities
%>
		<tr><!-- List groups in the log -->
		  <td colspan='2' height='20' class='tableHeading2'><a href='log.asp?search=yes&searchField=ID&searchText=<%=ID%>' class='tableHeadingLink'><b>Groups</b></td>
		  <td colspan='<%=colSpan-2%>' class='tableHeading2' align='right'><%=pageInfoNewGroupHtml%></td>
		</tr>
<%
'			List groups assigned to this account
			groupCount = 0
			openGroupCount = 0
			SQL = "SELECT info.logID, info.activeRecord, info.groupCode, info.groupName, info.dateClosed FROM info WHERE info.ID=" & ID & " ORDER BY groupCode DESC"
'			Response.Write("<br>SQL=" & SQL )
'			Response.flush
			rsDB.Open SQL, logConn,1,1
			if not rsDB.BOF and not rsDB.EOF then ' display records
				rowFormat = "tableFont"
				singleStyle = "style='background-color: #eeeeee;'"
				while not rsDB.EOF
					groupCount = groupCount + 1 ' count records displayed only
					if isNull(rsDB("dateClosed")) then openGroupCount = openGroupCount + 1 ' count records displayed only
					logID = rsDB("logID")
					
					groupCode = rsDB("groupCode")
					groupCodeHtml = groupCode
					if not(rsDB("activeRecord")) then groupCodeHtml = "<strike>" & groupCode & "</strike>"
					
					groupName = rsDB("groupName")
					groupNameHtml = groupName
					if not(rsDB("activeRecord")) then groupNameHtml = "<strike>" & groupName & "</strike>"
					
					if not isNull(rsDB("dateClosed")) then
						groupCodeHtml = "<font color='#999999'>" & groupCodeHtml & "</font>"
						groupNameHtml = "<font color='#999999'>" & groupNameHtml & "</font>"
					end if
					
					groupDisplayLink = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='linkSmall'>"
					emailAutoEmailsHtml = "<a href='../" & application("cartFolder") & "/group_tools.asp?task=autoEmails&gc=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_emailer.gif' width='18' height='18' border='0'></a>" ' &nbsp;Email Group Leader 'Group instructions and login codes'
					
				'	closeGroupHtml = "<a href='../" & application("cartFolder") & "/group_close.asp?gc=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_close_group.gif.gif' width='18' height='18' border='0'></a>"
					closeGroupHtml = "<a href='groups_close.asp?gc=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_close_group.gif' width='18' height='18' border='0'></a>"
					if not isNull(rsDB("dateClosed")) then closeGroupHtml = "&nbsp;"
					
					Response.Write("<tr class='fontSmall' " & singleStyle & ">" & chr(10))
				'	Response.Write("	<td align='right' style='border: #666666; border-style: solid; border-top-width: 0px; border-right-width: 0px; border-bottom-width: 0px; border-left-width: 1px;'>" & groupDisplayLink & groupCodeHtml & "</a>&nbsp;</td>" & chr(10))
				'	Response.Write("	<td><a href='log_edit.asp?logID=" & logID & "' class='formFieldLink'><img src='../images/system/icon_system_log_edit.gif' alt='Edit group log' width='18' height='18' border='0'></a></td>" & chr(10))
					Response.Write("	<td style='border: #666666; border-style: solid; border-top-width: 0px; border-right-width: 0px; border-bottom-width: 0px; border-left-width: 1px;'><a href='log_edit.asp?logID=" & logID & "' class='formFieldLink'><img src='../images/system/icon_system_log_edit.gif' alt='Edit group log' width='18' height='18' border='0'></a></td>" & chr(10))
					Response.Write("	<td align='right'>" & groupDisplayLink & groupCodeHtml & "</a>&nbsp;</td>" & chr(10))
					Response.Write("	<td colspan='1'>" & groupDisplayLink & groupNameHtml & "</a></td>" & chr(10))
					Response.Write("	<td>" & closeGroupHtml & "</td>" & chr(10))
					Response.Write("	<td>" & emailAutoEmailsHtml & "</td>" & chr(10))
					Response.Write("	<td><a href='../" & application("cartFolder") & "/reports_group_summary.asp?gc=" & groupCode & "' class='formFieldLink'><img src='../images/system/icon_system_reports_group.gif' alt='Group Summary Report' width='18' height='18' border='0'></a></td>" & chr(10))
					Response.Write("</tr>" & chr(10))
					
					rsDB.MoveNext
						
					if rowFormat = "tableFont" then
						rowFormat = "tableFont2"
						singleStyle = "style='background-color: #ffffff;'"
						else
							rowFormat = "tableFont"
							singleStyle = "style='background-color: #eeeeee;'"
					end if
				wend

				else ' none found
					Response.Write("<tr><td colspan='" & colSpan & "'>No groups are assigned to this leader.</td></tr>" & chr(10))
			end if
			rsDB.close

			if groupCount > 0 then
				Response.Write("<tr class='fontSmall'><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='235' height='2'></td></tr>")
				Response.Write("<tr class='fontSmall'><td colspan='" & colSpan & "'><font color='#663300'>" & formatS(groupCount,"group is","groups are") & " in this account.</td>" & chr(10))
		'		if openGroupCount > 0 then
					Response.Write("<tr class='fontSmall'><td colspan='" & colSpan & "'><font color='#663300'>" & formatS(openGroupCount,"group is","groups are") & " open.</td>" & chr(10))
		'		end if
			end if
%>
		<tr>
		  <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='20'></td>
		</tr>
		<tr><!-- List group request -->
		  <td colspan='<%=colSpan%>' height='20' class='tableHeading2'><a href='leads.asp?search=yes&searchField=fullName&searchText=<%=lastName%>&searchFilter=8' class='tableHeadingLink'><b>Group Requests</b></td>
		</tr>
<%
'			List groups request
			requestCount = 0
			SQL = "SELECT account.ID, account.activeRecord, account.dateAdded, account.email, groupInfo.groupName, groupInfo.dateLogged FROM account INNER JOIN groupInfo ON account.ID=groupInfo.ID WHERE dateLogged IS NULL AND groupInfo.leaderID=" & ID & " ORDER BY dateAdded DESC"
'			Response.Write("<br>SQL=" & SQL )
'			Response.flush
			rsDB.Open SQL, recordsConn,1,1
			if not rsDB.BOF and not rsDB.EOF then ' display records
				rowFormat = "tableFont"
				singleStyle = "style='background-color: #eeeeee;'"
				while not rsDB.EOF
					requestCount = requestCount + 1

					requestID = rsDB("ID")
					dateAdded = setDate(rsDB("dateAdded"))' ../ssi/functions_record_display

					fullName = rsDB("groupName")
					if isNull(fullName) then firstName = "No name on file"
					if len(fullName) > 22 then fullName = left(fullName,20) & ".."
			'		if not(rsDB("activeRecord")) then fullName = "<strike>" & fullName & "</strike>"
					if isDate(rsDB("dateLogged")) then fullName = "<strike>" & fullName & "</strike>"
					fullNameLink = "<a href='follow_up_edit.asp?ID=" & requestID & "' class='tableLink'>" & fullName & "</a>"
					
					newGroupIconLink = "<a href='log_edit.asp?logID=0&ID=" & ID & "&cID=" & requestID & "' class='tableLink'><img src='../images/system/icon_system_log_new.gif' width='18' height='18' border='0'></a>"
					leadIconLink = "<a href='follow_up_edit.asp?ID=" & requestID & "' class='tableLink'><img src='../images/system/icon_system_leads_display.gif' width='18' height='18' border='0'></a>"
					
				'	dateLogged = rsDB("dateLogged")
										
					Response.Write("<tr class='fontSmall' " & singleStyle & ">" & chr(10))
					Response.Write("	<td colspan='2' align='right' style='border: #666666; border-style: solid; border-top-width: 0px; border-right-width: 0px; border-bottom-width: 0px; border-left-width: 1px;'>" & dateAdded & "&nbsp;</td>" & chr(10))
					Response.Write("	<td colspan='2'>" & fullNameLink & "</td>" & chr(10))
					Response.Write("	<td>" & newGroupIconLink & "</td>" & chr(10))
					Response.Write("	<td>" & leadIconLink & "</td>" & chr(10))
					Response.Write("</tr>" & chr(10))
					
					rsDB.MoveNext
						
					if rowFormat = "tableFont" then
						rowFormat = "tableFont2"
						singleStyle = "style='background-color: #ffffff;'"
						else
							rowFormat = "tableFont"
							singleStyle = "style='background-color: #eeeeee;'"
					end if
				wend

				else ' none found
					Response.Write("<tr><td colspan='" & colSpan & "'>No group requests are waiting approval</td></tr>" & chr(10))
			end if
			rsDB.close

			if requestCount > 0 then
				Response.Write("<tr class='fontSmall'><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='235' height='2'></td></tr>")
				Response.Write("<tr class='fontSmall'><td colspan='" & colSpan & "'><font color='#663300'>" & formatS(requestCount,"request is","requests are") & " assigned and awaiting setup.</td>" & chr(10))
			end if
			
'			Spacer
			Response.Write("  <tr><td colspan='" & colSpan & "'>&nbsp;</td></tr>" & chr(10))
			Response.Write("</table>" & chr(10))

'			Order history
			oldColspan = colSpan
			colSpan = 9
%>			
			<table class='tableFont' align='center' border='0' cellpadding='0' cellspacing='0' width='235'>
			<tr><!-- List Orders for this leader -->
			  <td colspan='2' height='20' class='tableHeading2'><a href='orders.asp?search=yes&searchField=ID&searchText=<%=ID%>' class='tableHeadingLink'><b>Order History</b></td>
			  <td colspan='<%=colSpan-2%>' class='tableHeading2' align='right'><%=pageInfoNewOrderHtml%></td>
			</tr>
<%
			SQL = "SELECT orders.orderID, orders.orderTypeID, orders.dateAdded, orders.dateEmailed, orders.shipDate, orders.datePaid, orders.dateCancelled, orders.invoiceTotal FROM orders WHERE ID = " & ID & " ORDER BY dateAdded DESC"
'			Response.Write("<br>SQL=" & SQL)
'			Response.flush
			subCount = 0
			itemCount = 0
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
				'	if orderTypeID = 4 or orderTypeID = 6 or orderTypeID = 8 then invoiceTotalText = "<font color='#cc9933'>" & invoiceTotalText & "</font>"
				'	if orderTypeID = 2 then invoiceTotalText = "<font color='#aaaaaa'>" & invoiceTotalText & "</font>"
					
					paymentStatus = "&nbsp;"
				'	if isDate(rsDB("datePaid")) then paymentStatus = "&nbsp;<a href='javascript:doNothing()'><img src='../images/system/icon_dollar.gif' border='0' alt='Order paid " & rsDB("datePaid") & "'></a>"
					if isDate(rsDB("datePaid")) then paymentStatus = "<img src='../images/system/icon_dollar.gif' width='14' height='14' border='0' alt='Order paid " & rsDB("datePaid") & "'>"
					if isDate(rsDB("shipDate")) then subPreviewHtml = subPreviewHtml & "<font color='#999999'>"
					shipStatus = "&nbsp;"
				'	if isDate(rsDB("shipDate")) then shipStatus = "<a href='javascript:doNothing()'><img src='../images/system/icon_shipped.gif' width='13' height='12' border='0' alt='Order shipped " & rsDB("shipDate") & "'></a>"
					if isDate(rsDB("shipDate")) then shipStatus = "<img src='../images/system/icon_shipped.gif' width='14' height='14' border='0' alt='Order shipped " & rsDB("shipDate") & "'>"
					cancelStatus = "<img src='../images/spacer.gif' width='14' height='14'>"
					if isDate(rsDB("dateCancelled")) then
				'		cancelStatus = "<a href='javascript:doNothing()'><img src='../images/system/icon_cancelled.gif' width='14' height='12' border='0' alt='Order cancelled " & rsDB("dateCancelled") & "'></a>"
						cancelStatus = "<img src='../images/system/icon_cancelled.gif' width='14' height='14' border='0' alt='Order cancelled " & rsDB("dateCancelled") & "'>"
						invoiceTotalText = "<strike>" & invoiceTotalText & "</strike>"
						else
							subTotal = subTotal + invoiceTotal
					end if
					
					emailStatus = subPreviewHtml & "<img src='../images/system/icon_system_email_unsent.gif' width='14' height='14' border='0' alt='No email copy sent'></a>"
					if isDate(rsDB("dateEmailed")) then emailStatus = subPreviewHtml & "<img src='../images/system/icon_system_email_sent.gif' width='14' height='14' border='0' alt='Email copy sent " & rsDB("dateEmailed") & "'></a>"
					
					Response.Write("<tr class='fontSmall' " & singleStyle & ">" & chr(10))
					Response.Write("  <td height='20' colspan='1' style='border: #999999; border-style: solid; border-top-width: 0px; border-right-width: 0px; border-bottom-width: 0px; border-left-width: 1px;' align='right'>" & subPreviewHtml & "#" & subID & "</font></a></td>" & chr(10))
					Response.Write("  <td align='right'>" & subPreviewHtml & rsDB("dateAdded") & "</font></a></td>" & chr(10))
					Response.Write("  <td align='right'>" & subPreviewHtml & invoiceTotalText & "</font></a></td>" & chr(10))
					Response.Write("  <td width='14' align='center'>" & subPreviewIcon & "</td>" & chr(10))
					Response.Write("  <td width='14' align='center'>" & subEditIcon & "</td>" & chr(10))
					Response.Write("  <td width='14' align='center'>" & emailStatus & "</td>" & chr(10))
					Response.Write("  <td width='14' align='center'>" & paymentStatus & "</td>" & chr(10))
					Response.Write("  <td width='14' align='center'>" & shipStatus & "</td>" & chr(10))
					Response.Write("  <td width='14' align='center'>" & cancelStatus & "</td>" & chr(10))
					Response.Write("</tr>" & chr(10))
										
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
				Response.Write("<tr class='fontSmall'><td colspan='" & colSpan & "'><font color='#663300'>" & formatS(subCount,"order","orders") & " on file. Orders total:&nbsp;" & currencyTest(subTotal) & "</td>" & chr(10))
			end if
			
'			Spacer
			Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer.gif' width='10' height='10'></td></tr>" & chr(10))
%>
			</table>

			<table class='tableFont' align='center' border='0' cellpadding='0' cellspacing='0' width='235'>
			<tr>
			  <td colspan='<%=colSpan%>' height='20' class='tableHeading2'><b>Utilities</b></td><!--<br><img src='../images/spacer_h1.gif' width='235' height='2'>-->
			</tr><!--
			<tr>
			  <td valign='top' style='border: #999999; border-style: solid; border-top-width: 0px; border-right-width: 0px; border-bottom-width: 0px; border-left-width: 1px;'><img src='../images/nav_dot_td.gif' width='10' height='18'>&nbsp;</td>
			  <td colspan='<%=colSpan-1%>'><a href='../<%=application("emailerFolder")%>/emailer_create.asp?newEmail=true&templateType=html&custom=access&ID=<%=ID%>' class='linkMed'>Resource Center Introduction</a><br>
			  <font class='fontSmall'>Email <%=firstName%> instructions for using the Resource Center including their username and password login codes.<br>&nbsp;</font></td>
			</tr>-->
			<tr>
			  <td valign='top' style='border: #999999; border-style: solid; border-top-width: 0px; border-right-width: 0px; border-bottom-width: 0px; border-left-width: 1px;'><img src='../images/system/icon_system_emailer.gif' width='18' height='18'>&nbsp;</td>
			  <td colspan='<%=colSpan-1%>'>Automatic Emails:<br>
			  <font class='fontSmall'>Click the 'email' envelope icon in the groups list to send automatic emails like the 'Group Leader Introduction' email or 'Group Participant Log-in Codes' email.<br>&nbsp;</font></td>
			</tr>
			<tr>
			  <td valign='top' style='border: #999999; border-style: solid; border-top-width: 0px; border-right-width: 0px; border-bottom-width: 0px; border-left-width: 1px;'><img src='../images/nav_dot_td.gif' width='10' height='18'>&nbsp;</td>
			  <td colspan='<%=colSpan-1%>'><%=asiIntranetLink%><br>
			  <font class='fontSmall'><%=asiIntranetText%><br>&nbsp;</font></td>
			</tr>		
<%
			Response.Write("<tr class='fontSmall'><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='235' height='2'></td></tr>")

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
  <p><div align='center'><center><input type='submit' class='submit' value='Save Information' id='submit1' name='submit1'></center></div></p>
</noscript>

</form>

<form method='post' action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type='hidden' name='box1' value='<%=ID%>'>
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>