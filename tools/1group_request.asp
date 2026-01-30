<%
'	Phase 8.0 10/12/2005, 1/20/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	menuName = "groups"
	
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%	
'	+++++	Define page vars
	frameName = "1group_request"
	tableWidth = 670
	colspan = 2

	pageTitle = "Study Group Request"
	
	Set rsDB = Server.CreateObject("ADODB.Recordset") ' for showStates sub. and countries list

'	The session("accountType") is already set if a group leader is logged in
	if session("accountType") = "" or isNull(session("accountType")) or session("accountType") = 0 then session("accountType") = 1 ' web visitor
	
	eCode = Request.QueryString("eCode")

	if eCode = "" and session("memberAccess") then ' leader logged in
		SQL = "SELECT account.firstName, account.lastName, account.email, accountInfo.phoneNum, accountInfo.billAdd, accountInfo.billCity, accountInfo.billState, accountInfo.billZip, accountInfo.billCountry, accountInfo.companyName, accountInfo.howLearnedAbout, groupInfo.orderTypeID, groupInfo.preferredUsername, groupInfo.preferredPassword FROM (account INNER JOIN accountInfo ON account.ID=accountInfo.ID) LEFT JOIN groupInfo ON account.ID=groupInfo.ID WHERE account.ID = " & session("memberID")
		rsDB.Open SQL, recordsConn, 0, 1
		if not rsDB.EOF and not rsDB.BOF then ' account found
			emailSent = true
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			email = rsDB("email")
			phoneNum = rsDB("phoneNum")
			billAdd = rsDB("billAdd")
			billCity = rsDB("billCity")
			billState = rsDB("billState")
			billZip = rsDB("billZip")
			billCountry = rsDB("billCountry")
			companyName = rsDB("companyName")
			howLearnedAbout = rsDB("howLearnedAbout")
			orderTypeID = rsDB("orderTypeID")
			preferredUsername = rsDB("preferredUsername")
			preferredPassword = rsDB("preferredPassword")
	'		accountNotes = rsDB("accountNotes")
		end if
		rsDB.close		
	end if
	
'	if eCode = "" then
'		orderTypeID = 0 ' web 
		
'	end if
	
	onLoad = "document.editForm.groupName.focus();"
	if eCode <> "" then ' validation error - retrieve existing info from fields
		dateAdded = Request.Form("dateAdded")
		acceptOffers = Request.Form("acceptOffers")
		
		groupName = Request.Form("groupName")
		companyName = Request.Form("companyName")
		firstName = Request.Form("firstName")
		lastName = Request.Form("lastName")
		email = Request.Form("email")
		phoneNum = Request.Form("phoneNum")
		howLearnedAbout = Request.Form("howLearnedAbout")
		accountNotes = Request.Form("accountNotes")
		
		billAdd = Request.Form("billAdd")
		billAdd2 = Request.Form("billAdd2")
		billCity = Request.Form("billCity")
		billState = Request.Form("billState")
		billZip = Request.Form("billZip")
		billCountry = Request.Form("billCountry")
		
		orderTypeID = Request.Form("orderTypeID")
		preferredUsername = Request.Form("preferredUsername")
		preferredPassword = Request.Form("preferredPassword")
		
		asiUsers = Request.Form("asiUsers")
		oasiUsers = Request.Form("oasiUsers")
		assetUsers = Request.Form("assetUsers")
'		doubleUsers = Request.Form("doubleUsers")
		resultsAccess = Request.Form("resultsAccess")
'		starterKit = Request.Form("starterKit")
		
		dateStart = Request.Form("dateStart")
		dateEnd = Request.Form("dateEnd")
		
		dim eText(23)' single message validation system
		eText(1) = "Please enter your first name."
		eText(2) = "Please enter a suggested username that is different<br>than the suggested password."
		eText(3) = "Please enter your last name."
		eText(4) = "Please enter an email address."
		eText(5) = "Please enter a valid email address."
		eText(6) = "Please enter five to fifteen characters for the suggested username.<br>(Numbers and letters only)"
		eText(7) = "Please enter five to fifteen characters for the suggested password.<br>(Numbers and letters only)"
		eText(8) = "The comments text you entered is " & eCodeInfo & " characters long.<br>Please limit it to 250 characters."
		eText(9) = "Please enter a 10 digit phone number"
		eText(15) = "Please tell us how you learned about the " & application("companyName") & " website."
		eText(16) = "Please tell us how many ASI, OASI, or ASSET participants you expect in this group.<br>The value for all three cannot be zero."
		eText(17) = "Please select the type of research that best describes how this group will be used."
		eText(18) = "There must be at least one ASI for each OASI requested.<br>Please adjust the number of ASI's or OASI's requested."
		eText(19) = "Please enter the approximate date this group should be opened<br>so that participants can log in and use an Inventory online.<br>Enter the date in the format month/day/year (Example: 3/1/2007)"
		eText(20) = "Please enter a date to open this group that is in the future, not the past."
		eText(21) = "Please enter the approximate date this group should be closed.<br>The closing date must be greater than the opening date and<br>should be entered in the format month/day/year (Example: 3/1/2007)." ' <br>so graphs and results can be created and provided to you
		eText(22) = "Please enter a date to close this group that is in the future<br>of the date selected for opening the group.<br>Enter the date in the format month/day/year (Example: 3/1/2007)"
		eText(23) = "Please enter a name or title for this group that is at least 10 characters long."
		
		eText(10) = "Please enter your street address"'2
		eText(11) = "Please enter your city"'3
		eText(12) = "Please enter the state you live in"'4
		eText(13) = "Please enter your zip code"'5
		eText(14) = "Please select the country you live in"'6
		
		select case (eCode)
			case 1
				onLoad = "document.editForm.firstName.focus();document.editForm.firstName.select()"
			case 3
				onLoad = "document.editForm.lastName.focus();"
			case 4
				onLoad = "document.editForm.email.focus();"
			case 5
				onLoad = "document.editForm.email.focus();document.editForm.email.select()"
			case 8
				onLoad = "document.editForm.accountNotes.focus();"
			case 9
				onLoad = "document.editForm.phoneNum.focus();"
			case 23
				onLoad = "document.editForm.groupName.focus();"
			
			case 15
				onLoad = "document.editForm.howLearnedAbout.focus();"
			case 16,18
				onLoad = "document.editForm.asiUsers.focus();"
			case 17
				onLoad = "document.editForm.orderTypeID.focus();"
			case 19,20
				onLoad = "document.editForm.dateStart.focus();"
			case 21,22
				onLoad = "document.editForm.dateEnd.focus();"
'			Moving to these fields on the form make the error message at the top of the page not visible			
'			case 10
'				onLoad = "document.editForm.billAdd.focus();"
'			case 11
'				onLoad = "document.editForm.billCity.focus();"
'			case 12
'				onLoad = "document.editForm.billState.focus();"
'			case 13
'				onLoad = "document.editForm.billZip.focus();"
'			case 14
'				onLoad = "document.editForm.billCountry.focus();"
			case 10,11,12,13,14
				onLoad = ""
		end select

		else ' first time to page
			dateAdded = date()
			acceptOffers = true
	end if
%>
	
<title><%=application("baseTitle")%><%=pageTitle%></title>
<meta name="description" content="<%=pageTitle%> for the use of the Individual and Organizational Achieving Styles Inventories (ASI/OASI) and the Achieving Styles and Connective Leadership models">
<meta name="keywords" content="Achieving,Styles,Institute,intensive,Training,Seminar,Individual,Organizational,Achieving Styles,Inventories,ASI,OASI,Connective,Leadership,model">

<link rel="stylesheet" href="../styles.css" type="text/css">

<script language="javascript">
<!--
	function send() {
		document.editForm.submit();
		}
//-->
</script>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 250px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 80px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatSmall { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 30px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatLong { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 400px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 250px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 400px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" background="../images/background.gif">

<!--#include virtual="/ssi/banner_cprc.asp" -->

<div align="center"><center>
<table class='tableStyle1a' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td>
	<table border="0" class='formField' cellpadding="0" cellspacing="0" width="100%">
  <tr>
    <td width="200"><img src="../images/spacer.gif" width="200" height="2"></td>
    <td width="<%=tableWidth-200%>"><img src="../images/spacer.gif" width="<%=tableWidth-200%>" height="2"></td>
  </tr><!--
  <tr>
    <td align="center" colspan="<%=colspan%>"><img src="../images/banner_inventory.gif" border="0" WIDTH="200" HEIGHT="42"></td>
  </tr>-->

<form method="post" action="<%=frameName%>_submit.asp" name="editForm" id="editForm">
<input type="hidden" name="dateAdded" value="<%=dateAdded%>"> 
<input type="hidden" name="acceptOffers" value="<%=acceptOffers%>"><!-- default -->

  <tr class="fontMed">
	<td colspan="<%=colspan%>"><%
	if eCode <> "" then
		Response.Write("<p align='center'><img src='../images/system/icon_ex.gif'>&nbsp;<b>More information is required.</b><br><font class='formFieldReq'><b>" & eText(eCode) & "</font><br>&nbsp;</p>")
		else
%>
		  <tr class="fontMed"><td colspan="<%=colspan%>"><b>Please provide the following information to request a study group</b> <!-- If you have worked with the ASI in the past <a href='account_login.asp?task=login' class='linkMed'>please log in to the Resource Center</a> and place an order for a group using the advanced group order system.--><br>&nbsp;</td></tr>
<%
	end if 
%>
	</td>
  </tr>
  <tr>
	<td colspan="<%=colspan%>">
	<table class='tableStyle1itop' align='center' cellpadding='0' cellspacing='0' width='100%'>
	  <tr>
		<td height='26'>Group Leader Contact Information</small></td>
	  </tr>
	</table>
	<table class="tableStyle2i" cellpadding="0" cellspacing="0" border="0" width="100%">
	  <tr>
		<td width="200"><img src="../images/spacer.gif" width="200" height="1"></td>
		<td width="<%=tableWidth-200%>"><img src="../images/spacer.gif" width="<%=tableWidth-200%>" height="1"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Name or title of group:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatLong" type="text" size="100" name="groupName" value="<%=groupName%>" maxlength="100"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Company name:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="companyName" value="<%=companyName%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;First name:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="firstName" value="<%=firstName%>" maxlength="30">&nbsp;<font class="formFieldReq">* Required fields</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Last name:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="lastName" value="<%=lastName%>" maxlength="30"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Email address:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="email" value="<%=email%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Phone number:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="phoneNum" value="<%=phoneNum%>" maxlength="30"></td>
	  </tr><!--	  <tr>		<td align='right' height='22'>&nbsp;Email specials:&nbsp;</td>		<td class="formField"><input type="checkbox" name="acceptOffers" value="true" <%if acceptOffers then Response.Write(" checked")%>>&nbsp;Yes, I would like occasional email specials</td>	  </tr>-->
	  <tr>
		<td height="22" colspan="2">&nbsp;How did you learn about the <%=application("companyName")%>?&nbsp;<font class="formFieldReq">*</font></td>
	  </tr>
	  <tr>
		<td align="right" height="22"></td>
		<td class="formField"><%Call showLearnedAbout(howLearnedAbout,0)'ssi/product_functions.asp%></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan-1%>" valign='top'>&nbsp;Additional&nbsp;comments:<br><font class='fontSmall'>(Please enter any comments, special cases, username/password requests, or questions)</td>
		<td><textarea class="editFormTextAreaFormat" cols="50" name="accountNotes" rows="4" maxlength='250' wrap="virtual"><%=accountNotes%></textarea></td>
	  </tr>
	</table>
	</td>
  </tr>
  <tr>
	<td colspan="<%=colspan%>">&nbsp;</td>
  </tr>
  <tr>
	<td colspan="<%=colspan%>">
	<table class='tableStyle1itop' align='center' cellpadding='0' cellspacing='0' width='100%'>
	  <tr>
		<td height='26'>Group Details</td>
	  </tr>
	</table>	
	<table class="tableStyle2i" cellpadding="0" cellspacing="0" border="0" width="100%">
	  <tr>
		<td width="200"><img src="../images/spacer.gif" width="200" height="1"></td>
		<td width="<%=tableWidth-200%>"><img src="../images/spacer.gif" width="<%=tableWidth-200%>" height="1"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Type of research:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>">
<%
'		Do not use getOrderType(orderTypeID,"menu")
'		This routine displays different html
		Response.Write("<select class='editFormSelectFieldFormat' name='orderTypeID'>" & chr(10))
		Response.Write("<option value=''>- Which best describes your group?</option>" & chr(10))
		
		SQL = "SELECT orderTypes.orderTypeID, orderTypes.orderType FROM orderTypes ORDER BY orderTypeID"
		rsDB.open SQL, recordsConn, 0, 1
		while not rsDB.eof
			subID = rsDB("orderTypeID")
			
			Response.Write("<option value='" & subID & "'")' orderTypeID to be saved in db
			if cStr(orderTypeID) = cStr(subID) then Response.Write(" selected")
			Response.Write(">" & rsDB("orderType") & "</option>" & chr(10))
			
			rsDB.movenext
		wend
		rsDB.close
		Response.Write("</select>" & chr(10))
		
%>		&nbsp;<img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="../documents/ASI_Pricing.pdf" class="linkMed" target='_blank'>Pricing Schedule</a></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Individual Inventories:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="asiUsers" value="<%=asiUsers%>" maxlength="6">&nbsp;Number of participants that will use an <b>ASI</b></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Organizational Inventories:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="oasiUsers" value="<%=oasiUsers%>" maxlength="6">&nbsp;Number of participants that will use an <b>OASI</b></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Situational Evaluations:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="assetUsers" value="<%=assetUsers%>" maxlength="6">&nbsp;Number of participants that will use an <b>ASSET</b></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;View results instantly:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input type="checkbox" name="resultsAccess" value="true" <%if resultsAccess then Response.Write(" checked")%>>Yes, participants will view their results online</td>
	  </tr><!--
	  <tr>
		<td height="22">&nbsp;Request the Starter Kit:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input type="checkbox" name="starterKit" value="true" <%if starterKit then Response.Write(" checked")%>>Yes, I would like the <a href="../documents/ASI_Pricing.pdf" class="linkMed" target='_blank'>ASI Starter Kit</a>.</td>
	  </tr>-->
	  <tr>
		<td height="22">&nbsp;Start Date:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="dateStart" value="<%=dateStart%>" maxlength="10">&nbsp;Approximate date this group should be opened</td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;End Date:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="dateEnd" value="<%=dateEnd%>" maxlength="10">&nbsp;Approximate date this group should be closed</td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Suggested username:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="preferredUsername" value="<%=preferredUsername%>" maxlength="15">&nbsp;Participants use to take an Inventory online&nbsp;&nbsp;<font class='fontSmall'>(5-15 characters)</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Suggested password:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="preferredPassword" value="<%=preferredPassword%>" maxlength="15">&nbsp;Participants use to take an Inventory online&nbsp;&nbsp;<font class='fontSmall'>(5-15 characters)</font></td>
	  </tr>
	</table>
	</td>
  </tr>
  <tr>
	<td colspan="<%=colspan%>">&nbsp;</td>
  </tr>
  <tr>
	<td colspan="<%=colspan%>">
	<table class='tableStyle1itop' align='center' cellpadding='0' cellspacing='0' width='100%'>
	  <tr>
		<td height='26'>Group Leader Address Information</td>
	  </tr>
	</table>	
	<table class="tableStyle2i" cellpadding="0" cellspacing="0" border="0" width="100%">
	  <tr>
	  <tr>
		<td width="200"><img src="../images/spacer.gif" width="200" height="1"></td>
		<td width="<%=tableWidth-200%>"><img src="../images/spacer.gif" width="<%=tableWidth-200%>" height="1"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Address:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="46" name="billAdd" value="<%=billAdd%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Address2:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="46" name="billAdd2" value="<%=billAdd2%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;City:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="billCity" value="<%=billCity%>" maxlength="30"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;State:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td><% call showStates("billState",billState)	%></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Zip code:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="20" name="billZip" value="<%=billZip%>" maxlength="20"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Country:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td><% call showCountries("billCountry",billCountry)%></td>
	  </tr>
	</table>
	</td>
  </tr>
</table>
<div align="center">&nbsp;<br><input class="submit" type="submit" value="Request Study Group" id="submit1" name="submit1"></div>
</form>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>
<%
	set rsDB = nothing
%>