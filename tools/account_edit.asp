<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	menuName = "cart"

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "customer"
	frameName = "account"
	extraWidth = 22
	tableWidth = 792 - extraWidth
	colSpan = 3
	
	pageTitle = "Account Profile"
	checkOutStep = 2
		
	useSameShip = false'true' = Enable separate bill to and ship to addresses 
	if not session("memberAccess") and not session("passAccess") then Response.Redirect("account_login.asp?task=logout")
	
	eCode = Request.QueryString("eCode")
	ID = session("memberID")
	if not isNumeric(ID) or ID = "" then ID = Request.QueryString("ID")' account ID' 0 means this is a new record
	if not isNumeric(ID) or ID = "" then Response.Redirect("account_login.asp")
	
	Set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	saveInfoText = "continue to checkout"
	directCheckoutHtml = "<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;If this information has not changed since your last order you can <a href='javascript:send();' class='linkMed'>go directly to checkout</a>."

	if Session("cartItem") = 0 then ' no items in cart
		saveInfoText = "save the changes"
		directCheckoutHtml = ""
	end if
	if ID > 0 then ' existing record
		if eCode = "" then ' no validation error - first time to page - set fields from db
'			+++++	Begin account variable retreival: 9/21/5
			SQL = "SELECT account.*, accountinfo.*  FROM records.account LEFT JOIN records.accountinfo ON account.ID=accountinfo.ID WHERE account.ID=" & ID
'			Response.Write("<br>SQL=" & SQL )
			rsDB.Open SQL, recordsConn, 1,1
			if rsDB.BOF and rsDB.EOF then ' no account found
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect( frameName & ".asp?msgCode=0&search=hold")
			end if
			
			dateAdded = rsDB("dateAdded")
			if not isDate(dateAdded) then dateAdded = date()
			activeRecord = CBool(rsDB("activeRecord"))
					
			accountType = rsDB("accountType")
			proCatID = rsDB("proCatID")
				
'			title = rsDB("title")
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			email = rsDB("email")
			password = rsDB("password")
			acceptOffers = rsDB("acceptOffers")
	'		acceptNotices = rsDB("acceptNotices") ' automated emails
	'		howLearnedAbout = rsDB("howLearnedAbout")
				
			phoneNum = rsDB("phoneNum")
	'		phoneNumCell = rsDB("phoneNumCell")
			faxNum = rsDB("faxNum")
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

'			accountInfoPros table
'			proOrg = rsDB("proOrg") ' PS specific
'			proID = rsDB("proID") ' PS specific
'			dirName = rsDB("dirName") ' PS specific
'			dirPhone = rsDB("dirPhone") ' PS specific
'			dirEmail = rsDB("dirEmail") ' PS specific
			rsDB.close

'			Not displayed to customers
'			accountNotes stored in their own table
'			accountNotes = getAccountNotes(ID) ' ssi/functions_extras
		
'			+++++	End account variable retreival

		end if ' if eCode = ""	

		if firstName = "" then firstName = Request.Form("firstName")
		if lastName = "" then lastName = Request.Form("lastName")
		accountName = firstName & " " & lastName
		
'		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<b>Editing " & pageSingle & " #" & ID
'		pageInfo = pageInfo & ", " & accountName & "</b>"
		pageInfo = "<b>&nbsp;Change any information that needs updating then <a href='javascript:send();' class='linkMed'>" & saveInfoText & "</a>.</b>" & directCheckoutHtml & "<br>&nbsp;"
		
'		pageInfoDeleteHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>"
			
		else ' ID = 0 : new record
'			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b><font class='fontMed'>Adding a new " & pageSingle & "</font></b>"
			pageInfo = "<b>Please provide the following information.</b><br>&nbsp;"
			if eCode = "" then ' set defaults
				accountType = 3 ' retail customer
				proCatID = 0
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
	
'	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a><br>"
'	if Session("cartItem") > 0 then pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save_small.gif' width='14' height='14'>&nbsp;<a href='javascript:send();' class='linkMed'>Continue To Checkout</a>"
'	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"
	
'	onLoad = "document.editForm.firstName.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		eCodeInfo = Request.Form("eCodeInfo")
		activeRecord = Request.Form("activeRecord")
		dateAdded = Request.Form("dateAdded")
		
		accountType = Request.Form("accountType")
		proCatID = Request.Form("proCatID")
	
		firstName = Request.Form("firstName")
		lastName = Request.Form("lastName")
		email = Request.Form("email")
		password = Request.Form("password")
		acceptOffers = Request.Form("acceptOffers")
	'	acceptNotices = Request.Form("acceptNotices")
	'	howLearnedAbout = Request.Form("howLearnedAbout")

		phoneNum = Request.Form("phoneNum")
	'	phoneNumCell = Request.Form("phoneNumCell")
		faxNum = Request.Form("faxNum")
		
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
			
'		proOrg = Request.Form("proOrg") ' PS specific
'		proID = Request.Form("proID") ' PS specific
'		dirName = Request.Form("dirName") ' PS specific
'		dirPhone = Request.Form("dirPhone") ' PS specific
'		dirEmail = Request.Form("dirPhone") ' PS specific
		
'		Validation error codes
		dim msgText(25)
		msgText(1) = "Please enter your first name."
		msgText(3) = "Please enter your last name."
		msgText(4) = "Please enter an email address."
		msgText(5) = "Please enter a valid email address."
		
		msgText(6) = "Please enter 8 to 30 characters for a password."
		msgText(7) = "The password does not match the retyped password. Please re-enter them."
		msgText(8) = "That password is not acceptable, please choose another"' taken
		msgText(9) = "Please enter a 10 digit phone number'"
		msgText(15) = "Please tell us how you learned about<br>the " & application("companyName") & " website."
	
		msgText(10) = "Please enter a billing street address"'2
		msgText(11) = "Please enter a billing city"'3
		msgText(12) = "Please enter a billing state"'4
		msgText(13) = "Please enter a billing zip code"'5
		msgText(14) = "Please enter a billing country"'6

		msgText(20) = "Please enter a shipping street address"'1
		msgText(21) = "Please enter a shipping city"'2
		msgText(22) = "Please enter a shipping state"'3
		msgText(23) = "Please enter a shipping zip code"'4
		msgText(24) = "Please enter a shipping country"'5
		msgText(25) = "Please enter a persons name to ship this order to"

		select case (eCode)
			case 1
				onLoad = "document.editForm.firstName.focus();document.editForm.firstName.select();"
			case 2
				onLoad = "document.editForm.middleI.focus();document.editForm.middleI.select();"
			case 3
				onLoad = "document.editForm.lastName.focus();"
			case 4
				onLoad = "document.editForm.email.focus();"
			case 5
				onLoad = "document.editForm.email.focus();document.editForm.email.select();"
			case 6,7,8
				onLoad = "document.editForm.password.focus();"
				password = ""
				password2 = ""
			case 9
				onLoad = "document.editForm.phoneNum.focus();"
			'case 15
				'onLoad = "document.editForm.howLearnedAbout.focus();"
			case 10
				onLoad = "document.editForm.billAdd.focus();"
			case 11
				onLoad = "document.editForm.billCity.focus();"
			case 12
				onLoad = "document.editForm.billState.focus();"
			case 13
				onLoad = "document.editForm.billZip.focus();"
			case 14
				onLoad = "document.editForm.billCountry.focus();"
			case 20
				onLoad = "document.editForm.shipAdd.focus();"
			case 21
				onLoad = "document.editForm.shipCity.focus();"
			case 22
				onLoad = "document.editForm.shipState.focus();"
			case 23
				onLoad = "document.editForm.shipZip.focus();"
			case 24
				onLoad = "document.editForm.shipCountry.focus();"
			case 25
				onLoad = "document.editForm.shipName.focus();"
		end select
	end if
	
	pageIconHtml = "<img src='../images/system/icon_system_intranet.gif' width='18' height='18' border='0'>"
%>

<html>
<head>
<!--#include virtual='/ssi/responsive/head3.asp'-->
<title><%=application("baseTitle")%><%=pageTitle%></title>
<script src="/Scripts/jquery.passwordstrengthverification.js"></script>

<script language="javascript">
<!--
	function send() {
		if (validate()) { document.editForm.submit(); }  // Submit form
	    return;
		}// send
	
	function validate() {
		form = document.editForm;
		
		return true;
		}// validate
		
	function setShipping() {// fill in shipping info with billing info
		var form = document.editForm
		//form.shipName.value = form.firstName.value + " " + form.lastName.value;
		form.shipAdd.value = form.billAdd.value;
		form.shipAdd2.value = form.billAdd2.value;
		form.shipCity.value = form.billCity.value;
		form.shipState.value = form.billState.value;
		form.shipZip.value = form.billZip.value;
		form.shipCountry.value = form.billCountry.value;
		}

	function clearShipping() {// clear shipping info
		var form = document.editForm
		//form.shipName.value = "";
		form.shipAdd.value = "";
		form.shipAdd2.value = "";
		form.shipCity.value = "";
		form.shipState.value = "";
		form.shipZip.value = "";
		form.shipCountry.value = <%=application("domesticShipCode")%>
		}
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">
<script src="../Scripts/jquery.passwordstrengthverification.js"></script>

<style>
	.editFormTextFormat {width: 180px;}
	.editFormSelectFieldFormat { 
	background-color: #eeeeee;
	font-family: arial, helvetica;
	font-size: 12px;
	width: 180px;
	border: 1px solid #6699CC;
	}
	.editFormTextAreaFormat {
	background-color: #eeeeee;
	font-family: arial, helvetica;
	font-size: 12px;
	height: 60px;
	width: 180px;
	border: 1px solid #6699CC;
	}

td{
	padding-bottom:4px;
}

input {
    border:1px solid #ccc;
}
input:focus {
    border:1px solid #034d91;
}

#pswd_info {
    width:200px;
    padding:15px;
    background:#fefefe;
    font-size:.875em;
    border-radius:1px;
    box-shadow:0 1px 1px #333;
    border:1px solid #ddd;
}
#pswd_info2 {
    width:200px;
    padding:15px;
    background:#fefefe;
    font-size:.875em;
    border-radius:1px;
    box-shadow:0 1px 1px #333;
    border:1px solid #ddd;
}
#pswd_info h4,#pswd_info2 h4 {
    margin:0 0 10px 0;
    padding:0;
    font-weight:normal;
}
#pswd_info::before,#pswd_info2::before {
    content: "\25B2";
    position:absolute;
    top:-12px;
    left:10%;
    font-size:14px;
    line-height:14px;
    color:#ddd;
    text-shadow:none;
    display:none;
}
.invalid {
    background:url(../images/silkiconset/cross.png) no-repeat 0 50%;
    padding-left:22px;
    line-height:24px;
    color:#ec3f41;
}
.valid {
    background:url(../images/silkiconset/accept.png) no-repeat 0 50%;
    padding-left:22px;
    line-height:24px;
    color:#3a7d34;
}
#pswd_info,#pswd_info2 {
    display:none;
}
ul, li {
    margin:0;
    padding:0;
    list-style-type:none;
}

</style>

</head>

<body onLoad="<%=onLoad%>">
<!--#include virtual='/ssi/navBarRC.asp'-->

<div align='center'><center>
<table class='tableStyle1i' width='<%=tableWidth%>' cellpadding='0' cellspacing='0'>
  <tr>
    <td align='left' height='26'>&nbsp;<%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
  <tr>
    <td width="180"></td>
	<td></td>
	<td>&nbsp;</td>
  </tr>
  
<form method='post' action='<%=frameName%>_update.asp?ID=<%=ID%>' id='editForm' name='editForm'>
<input type='hidden' name='dateAdded' value="<%=dateAdded%>">
<input type='hidden' name='task' value="<%=task%>">
<input type='hidden' name='accountType' value='<%=accountType%>'>
<input type='hidden' name='activeRecord' value='<%=activeRecord%>'>
<%
 	call displayValidationMsg(eCode,true) ' false = multiMessage: ../ssi/functions_extras
%>
  <tr>
	<td colspan='<%=colSpan%>'><%=pageInfo%></td>
  </tr>
<!--  <tr>
    <td height='22'>&nbsp;Title:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
    <td><% call showStates("billState",billState)	%><font class='formFieldReq'>* Required fields</font></td>
    <td>&nbsp;</td>
  </tr>-->
  <tr>
    <td height='22' style="width:240px;">&nbsp;First name:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
    <td><span style="color:#999;"><input type="text" class='editFormTextFormat' size="30" name="firstName" value="<%=firstName%>" maxlength="30" readonly style="color:#999;"> contact CLI for name change</span></td>
    <td>&nbsp;</td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Last name:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
    <td><input type="text" class='editFormTextFormat' size="30" name="lastName" value="<%=lastName%>" maxlength="30" readonly style="color:#999;"></td>
    <td>&nbsp;</td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Email address:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
    <td><input type="text" class='editFormTextFormat' size="30" name="email" value="<%=email%>" maxlength="50" style="width:280px !important;"></td>
    <td>&nbsp;</td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Password:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
    <td>
        <div id="container1"><a href="passwordChange.asp">change password</a></div>
</td>
    <td rowspan="5">    <div id="pswd_info">
    <h4><b>New password</b> must meet the following requirements:</h4>
    <ul>
        <li id="letter" class="invalid">At least <strong>one letter</strong></li>
        <li id="capital" class="invalid">At least <strong>one capital letter</strong></li>
        <li id="number" class="invalid">At least <strong>one number</strong></li>
        <li id="length" class="invalid">Be between <strong>8 - 32 characters</strong></li>
    </ul>
    </div><div id="container2">
    <div id="pswd_info2">
    <h4><b>Confirm password</b> must meet the following requirements:</h4>
    <ul>
        <li id="match" class="invalid">Passwords <strong>must match</strong></li>
    </ul>
    </div></div></td>
  </tr>
		
	
<%	
'	end if
%>
  <tr class='formField'>
    <td height='22'>&nbsp;Phone number:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
    <td><input type="text" class='editFormTextFormat' size="30" name="phoneNum" value="<%=phoneNum%>" maxlength="30"></td>
    </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Fax number:&nbsp;</td>
    <td><input type="text" class='editFormTextFormat' size="30" name="faxNum" value="<%=faxNum%>" maxlength="30"></td>
    </tr>
  <!--
  <tr class='formField'>
	<td height='22'>&nbsp;Profession:&nbsp;</td>
    <td><%'=getProfession("proCatID",proCatID,"proMenu")%></td>
  </tr>-->
<!--  <tr class='formField'>
    <td height='22'>&nbsp;Email specials:&nbsp;</td>
    <td><input type="checkbox" name="acceptOffers" value="true" <%if acceptOffers then Response.Write(" checked")%>>&nbsp;Yes, I would like email specials sent to me.</td>
  </tr>-->
<!--  <tr class='formField'>
    <td height='22' colspan='<%=colSpan%>'>&nbsp;How did you learn about the <%=application("companyName")%>?&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
  </tr>-->
<!--    <tr>
      <td height='22'></td>
	<td>&nbsp;<%'Call showLearnedAbout(howLearnedAbout,ID)'../ssi/functions_products.asp%></td>
	<td>&nbsp;</td>
    </tr>-->
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>
<img src='../images/spacer.gif' width='10' height='10'><br>
<table class='tableStyle1itop' align='center' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr>
	<td height='26'>&nbsp;Billing Address</td>
  </tr>
</table>

<div align="center"><center>
<table class="tableStyle2i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
  <tr class='formField'>
    <td colspan='2'>&nbsp;</td>
  </tr>
  <tr class='formField'>
    <td height='22' style="width:240px;">&nbsp;Address:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
    <td><input type="text" class='editFormTextFormat' size="46" name="billAdd" value="<%=billAdd%>" maxlength="50"></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Address2:&nbsp;</td>
    <td><input type="text" class='editFormTextFormat' size="46" name="billAdd2" value="<%=billAdd2%>" maxlength="50"></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;City:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
    <td><input type="text" class='editFormTextFormat' size="30" name="billCity" value="<%=billCity%>" maxlength="30"></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;State:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
    <td><% call showStates("billState",billState)	%></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Zip code:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
    <td><input type="text" class='editFormTextFormat' size="20" name="billZip" value="<%=billZip%>" maxlength="20"></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Country:&nbsp;</td>
    <td><% call showCountries("billCountry",billCountry)%></td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>
<img src='../images/spacer.gif' width='10' height='10'><br>
<table class='tableStyle1itop' align='center' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr>
	<td height='26'>&nbsp;Mailing Address</td>
  </tr>
</table>

<div align="center"><center>
<table class="tableStyle2i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
<%
	if useSameShip then
%>
		<tr>
		  <td height='22' colspan='<%=colSpan%>' align="center"><font color="#660000"><%=Application("companyName")%> can accept credit cards online using our secure server.<br>To protect against fraud the billing and shipping address must be the same and<br>your order will be shipped to the billing address above.<br>Special shipping arrangements may be possible.<br>Email <a href="mailto:<%=application("orderEmail")%>" class="linkMed"><%=Application("companyName")%></a> or call <%=Application("phoneNum")%> to discuss any order.</font></td>
		</tr>
		<input type='hidden' name="sameShip" value="true">
<%
		else ' Shipping address section below
%> 
<!--			<tr class='formField'>
			  <td height='22' colspan='<%=colSpan%>'><b>Should we ship your order to the billing address?</b>&nbsp;&nbsp;&nbsp;&nbsp;<input type="radio" name="sameShip" value="true"<%if sameShip then Response.Write(" checked")%> onClick="setShipping();">Yes&nbsp;&nbsp;<input type="radio" name="sameShip" value="false" <%if not sameShip then Response.Write(" checked")%> onClick="clearShipping();">No</td>
			</tr>-->
			
			<tr class='formField'>
			  <td height='22' style="width:240px;padding-top: 8px;">&nbsp;Mail to the same address?</td>
			  <td style="padding-top: 8px;"><input type='radio' name='sameShip' value='1' onclick="setShipping()"> Yes&nbsp;&nbsp;<input type='radio' name='sameShip' value='1' onclick="clearShipping()"> No</td>
			</tr>
			<tr class='formField'>
			  <td colspan='<%=colSpan%>'>&nbsp;</td>
			</tr>
			<tr class='formField'>
			  <td height='22'>&nbsp;Organization name:&nbsp;*</td>
			  <td><input type='text' class='editFormTextFormat' size='20' maxlength='50' name='companyName' value='<%=companyName%>'></td>
			</tr>
<!--			<tr class='formField'>
			  <td height='22'>&nbsp;Ship to name:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
			  <td><input type="text" class='editFormTextFormat' size="50" name="shipName" value="<%=shipName%>" maxlength='50'></td>
			</tr>-->
			<tr class='formField'>
			  <td height='22'>&nbsp;Address:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
			  <td><input type="text" class='editFormTextFormat' size="50" name="shipAdd" value="<%=shipAdd%>" maxlength='50'></td>
			</tr>
			<tr class='formField'>
			  <td height='22'>&nbsp;Address2:&nbsp;</td>
			  <td><input type="text" class='editFormTextFormat' size="50" name="shipAdd2" value="<%=shipAdd2%>" maxlength='50'></td>
			</tr>
			<tr class='formField'>
			  <td height='22'>&nbsp;City:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
			  <td><input type="text" class='editFormTextFormat' size="30" name="shipCity" value="<%=shipCity%>" maxlength='30'></td>
			</tr>
			<tr class='formField'>
			  <td height='22'>&nbsp;State:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
			  <td><% call showStates("shipState",shipState)	%></td>
			</tr>
			<tr class='formField'>
			  <td height='22'>&nbsp;Zip code:&nbsp;<font class='formFieldReq'>*</font>&nbsp;</td>
			  <td><input type="text" class='editFormTextFormat' size="20" name="shipZip" value="<%=shipZip%>" maxlength='20'></td>
			</tr>
			<tr class='formField'>
			  <td height='22'>&nbsp;Country:&nbsp;*</td>
			  <td><% call showCountries("shipCountry",shipCountry)%></td>
			</tr>
  
<%
	end if ' if useSameShip
	
	set rsDB = Nothing
%>
  <tr>
	<td colspan='<%=colSpan%>' align="center">&nbsp;</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>' height='22' align="center">
<%
	if Session("cartItem") = 0 then
		Response.Write("<input type='submit' class='submit' value='Save Information' id='submit1' name='submit1'>")
		else
			Response.Write("<input type='submit' class='submit' value='Continue To Checkout' id='submit1' name='submit1'>")
	end if

	Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;")
	Response.Write("<input type='button' class='submit cancel' onClick=""window.location.href='account.asp'"" value='Exit Without Saving' id='button2' name='button2'>")
'	noCart = true ' ssi/footer.asp

%>
	</td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>

</form>
<!--#include virtual='/ssi/responsive/footer.asp'-->

<script type="text/javascript">
$(document).ready(function(){
	$(".navPages").removeClass("active");
	$("#navPRFL").addClass("active");
});
</script>

</body>
</html>
