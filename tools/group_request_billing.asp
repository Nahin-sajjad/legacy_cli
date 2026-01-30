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
	frameName = "group_request"
	tableWidth = 670
	colspan = 2

	pageTitle = "Study Group Request"
	
	Set rsDB = Server.CreateObject("ADODB.Recordset") ' for showStates sub. and countries list

'	The session("accountType") is already set if a group leader is logged in
	if session("accountType") = "" or isNull(session("accountType")) or session("accountType") = 0 then session("accountType") = 1 ' web visitor
	
	eCode = Request.QueryString("eCode")

	if eCode = "" and session("memberAccess") then ' leader logged in
		'one-time-use-only-in-sql: Alter table accountInfo add column billingOrg text(50) in records database
		'one-time-use-only-in-sql: Alter table accountInfo add column billingName text(50) in records database
		'one-time-use-only-in-sql: Alter table accountInfo add column billingEmail text(50) in records database
		'one-time-use-only-in-sql: Alter table accountInfo add column billingPhone text(30) in records database
		'one-time-use-only-in-sql: Alter table accountInfo add column billingAdd text(50) in records database
		'one-time-use-only-in-sql: Alter table accountInfo add column billingAdd2 text(50) in records database
		'one-time-use-only-in-sql: Alter table accountInfo add column billingCity text(30) in records database
		'one-time-use-only-in-sql: Alter table accountInfo add column billingState text(30) in records database
		'one-time-use-only-in-sql: Alter table accountInfo add column billingZip text(20) in records database
		'one-time-use-only-in-sql: Alter table accountInfo add column billingCountry int in records database

		SQL = "SELECT account.firstName, account.lastName, account.email, accountInfo.phoneNum, accountInfo.billAdd, accountInfo.billAdd2, accountInfo.billCity, "
		SQL = SQL & " accountInfo.billState, accountInfo.billZip, accountInfo.billCountry, accountInfo.companyName, accountInfo.howLearnedAbout, "
		SQL = SQL & " accountInfo.billingOrg, accountInfo.billingName, accountInfo.billingEmail, accountInfo.billingPhone, "
		SQL = SQL & " accountInfo.billingAdd, accountInfo.billingAdd2, accountInfo.billingCity, accountInfo.billingState, accountInfo.billingZip, accountInfo.billingCountry, "
		SQL = SQL & " groupInfo.orderTypeID, groupInfo.asi360Users, groupInfo.asi360FName, groupInfo.asi360LName, groupInfo.asi360Age, "
		SQL = SQL & " groupInfo.asi360Gender, groupInfo.preferredFPUsername, groupInfo.preferredFPPassword, groupInfo.preferredUsername, "
		SQL = SQL & " groupInfo.preferredPassword FROM (account INNER JOIN accountInfo ON account.ID=accountInfo.ID) LEFT JOIN groupInfo "
		SQL = SQL & " ON account.ID=groupInfo.ID WHERE account.ID = " & session("memberID")
		rsDB.Open SQL, recordsConn, 0, 1
		if not rsDB.EOF and not rsDB.BOF then ' account found
			emailSent = true
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			email = rsDB("email")
			phoneNum = rsDB("phoneNum")
			
			glAdd = rsDB("billAdd") & ""
			glAdd2 = rsDB("billAdd2") & ""
			glCity = rsDB("billCity") & ""
			glState = rsDB("billState") & ""
			glZip = rsDB("billZip") & ""
			glCountry = rsDB("billCountry") & ""
			billingOrg = rsDB("billingOrg") & ""
			billingName = rsDB("billingName") & ""
			billingEmail = rsDB("billingEmail") & ""
			billingPhone = rsDB("billingPhone") & ""
			billingAdd = rsDB("billingAdd") & ""
			billingAdd2 = rsDB("billingAdd2") & ""
			billingCity = rsDB("billingCity") & ""
			billingState = rsDB("billingState") & ""
			billingZip = rsDB("billingZip") & ""
			billingCountry = rsDB("billingCountry") & ""
			
			if billingAdd = "" then billingAdd = glAdd
			if billingAdd2 = "" then billingAdd2 = glAdd2
			if billingCity = "" then billingCity = glCity
			if billingState = "" then billingState = glState
			if billingZip = "" then billingZip = glZip
			if billingCountry = "" then billingCountry = glCountry
			
			companyName = rsDB("companyName")
			howLearnedAbout = rsDB("howLearnedAbout")
			orderTypeID = rsDB("orderTypeID")
			preferredUsername = rsDB("preferredUsername")
			if preferredUsername=",, ,, ,, ,, ,, " then preferredUserName=""
			preferredPassword = rsDB("preferredPassword")
			if preferredPassword=",, ,, ,, ,, ,, " then preferredPassword=""
	'		accountNotes = rsDB("accountNotes")
	
			fp360Users = rsDB("asi360Users")
			fpfirstName = rsDB("asi360FName")
			fplastName = rsDB("asi360LName")
			fpage = rsDB("asi360Age")
			fpgender = rsDB("asi360Gender")
			preferredFPUsername = rsDB("preferredFPUsername")
			if preferredFPUsername=",, ,, ,, ,, ,, " then preferredFPUserName=""
			preferredFPPassword = rsDB("preferredFPPassword")
			if preferredFPPassword=",, ,, ,, ,, ,, " then preferredFPPassword=""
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
		
		glAdd = Request.Form("glAdd")
		glAdd2 = Request.Form("glAdd2")
		glCity = Request.Form("glCity")
		glState = Request.Form("glState")
		glZip = Request.Form("glZip")
		glCountry = Request.Form("glCountry")
		
		billingOrg = Request.Form("billingOrg")
		billingName = Request.Form("billingName")
		billingEmail = Request.Form("billingEmail")
		billingPhone = Request.Form("billingPhone")
		billingAdd = Request.Form("billingAdd")
		billingAdd2 = Request.Form("billingAdd2")
		billingCity = Request.Form("billingCity")
		billingState = Request.Form("billingState")
		billingZip = Request.Form("billingZip")
		billingCountry = Request.Form("billingCountry")
		
		orderTypeID = Request.Form("orderTypeID")
		preferredUsername = Request.Form("preferredUsername")
		if preferredUsername=",, ,, ,, ,, ,, " then preferredUserName=""
		preferredPassword = Request.Form("preferredPassword")
		if preferredPassword=",, ,, ,, ,, ,, " then preferredPassword=""
		
		grpType = Request.Form("grpType")'new
		'response.write("<br><b>grptype=" & grpTYpe & "</b>")
		asiUsers = Request.Form("asiUsers")
		oasiUsers = Request.Form("oasiUsers")
		assetUsers = Request.Form("assetUsers")
'		doubleUsers = Request.Form("doubleUsers")
		resultsAccess = Request.Form("resultsAccess")
'		starterKit = Request.Form("starterKit")

		fp360Users = Request.Form("fp360Users")
		if isNull(fp360Users) or fp360Users = "" then fp360Users = 0 else fp360Users = cInt(fp360Users)
		if fp360Users > 0 then asiUsers = 1
		fpfirstName = Request.Form("fpfirstName")
		fplastName = Request.Form("fplastName")
		fpage = Request.Form("fpage")
		fpgender = Request.Form("fpgender")
		fpinfo = Request.Form("fpinfo")	
		preferredFPUsername = Request.Form("preferredFPUsername")
		if preferredFPUsername=",, ,, ,, ,, ,, " then preferredFPUserName=""
		preferredFPPassword = Request.Form("preferredFPPassword")
		if preferredFPPassword=",, ,, ,, ,, ,, " then preferredFPPassword=""
		
		dateStart = Request.Form("dateStart")
		dateEnd = Request.Form("dateEnd")
		
		currDate = Date()
		if ecode=21 then
			dateEndDate=dateAdd("m",1,currDate)
		else
			dateEndDate=currDate
		end if
		
		dim eText(51)' single message validation system
		eText(1) = "Please enter your first name"
		eText(2) = "Please enter a suggested username that is different<br>than the suggested password"
		eText(3) = "Please enter your last name"
		eText(4) = "Please enter an email address"
		eText(5) = "Please enter a valid email address"
		eText(6) = "Please enter five to fifteen characters for the suggested username.<br>(Numbers and letters only)"
		eText(7) = "Please enter five to fifteen characters for the suggested password.<br>(Numbers and letters only)"
		eText(8) = "The comments text you entered is " & eCodeInfo & " characters long.<br>Please limit it to 250 characters"
		eText(9) = "Please enter a 10 digit phone number"
		eText(10) = "Please enter your street address"'2
		eText(11) = "Please enter your city"'3
		eText(12) = "Please enter the state you live in"'4
		eText(13) = "Please enter your zip code"'5
		eText(14) = "Please select the country you live in"'6
		eText(15) = "Please tell us how you learned about the " & application("companyName") & " website"
		eText(16) = "Please tell us how many ASI, OASI, or ASSET participants you expect in this group.<br>The value for all three cannot be zero"
		eText(17) = "Please select the type of research that best describes how this group will be used"
		eText(18) = "There must be at least one ASI for each OASI requested.<br>Please adjust the number of ASI's or OASI's requested"
		eText(19) = "Please enter the approximate date this group should be opened<br>so that participants can log in and use an Inventory online.<br>Enter the date in the format month/day/year (Example: " & currDate & ")"
		eText(20) = "Please enter a date to open this group that is in the future, not the past"
		eText(21) = "Please enter the approximate date this group should be closed.<br>The closing date must be greater than the opening date and<br>should be entered in the format month/day/year (Example: " & dateEndDate & ")" ' <br>so graphs and results can be created and provided to you
		eText(22) = "Please enter a date to close this group that is in the future<br>of the date selected for opening the group.<br>Enter the date in the format month/day/year (Example: " & currDate & ")"
		eText(23) = "Please enter a name or title for this group that is at least 10 characters long"
		eText(24) = "Please select a group type"'new
		eText(25) = "Please enter the number of evaluators who will take a 360"
		eText(26) = "Please enter the focal person's first name"
		eText(27) = "Please enter the focal person's last name"
		eText(28) = "Please enter the focal person's age"
		eText(29) = "Please enter the focal person's gender"
		eText(30) = "There must be at least 1 evaluator who will take a 360"
		eText(31) = "The focal person's age must be at least 18"
		eText(32) = "The focal person relevant information text you entered is " & eCodeFpInfo & " characters long<br>Please limit it to 250 characters"
		eText(33) = "Please enter a focal person username that is different<br>than the focal person password"
		eText(34) = "Please enter five to fifteen characters for the focal person password.<br>(Numbers and letters only)"
		eText(35) = "Please enter five to fifteen characters for the focal person username.<br>(Numbers and letters only)"
		eText(36) = "Please do not use the same username for the focal person as the suggested username for the general group"
		eText(37) = "Please do not use the same password for the focal person as the suggested password for the general group"
		eText(38) = "Invalid perferred username and password combination. Please change your perferred username and password"
		eText(39) = "Invalid focal username and password combination. Please change your focal username and password"
		eText(40) = "Please enter a Group Description"
		eText(41) = "Please enter a suggested username"
		eText(42) = "Please enter a suggested password"
		eText(43) = "Please enter your Billing Organization"
		eText(44) = "Please enter your Billing Person's Name"
		eText(45) = "Please enter your Billing Person's Email"
		eText(46) = "Please enter your Billing Person's Phone Number"
		eText(47) = "Please enter your Billing Address"
		eText(48) = "Please enter your Billing City"
		eText(49) = "Please enter your Billing State"
		eText(50) = "Please enter your Billing Zip code"
		eText(51) = "Please enter your Billing Country"
		
		select case (eCode)
			case 1
				onLoad = "document.editForm.firstName.focus();document.editForm.firstName.select()"
			case 2,6,41
				onLoad = "document.editForm.preferredUsername.focus();"
			case 3
				onLoad = "document.editForm.lastName.focus();"
			case 4
				onLoad = "document.editForm.email.focus();"
			case 5
				onLoad = "document.editForm.email.focus();document.editForm.email.select()"
			case 7,42
				onLoad = "document.editForm.preferredPassword.focus();"
			case 8,40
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
			case 25,30
				onLoad = "document.editForm.fp360Users.focus();"
			case 26
				onLoad = "document.editForm.fpfirstName.focus();"
			case 27
				onLoad = "document.editForm.fplastName.focus();"
			case 28,31
				onLoad = "document.editForm.fpage.focus();"
			case 29
				onLoad = "document.editForm.fpgender.focus();"
'				Moving to these fields on the form make the error message at the top of the page not visible			
'				case 10
'					onLoad = "document.editForm.glAdd.focus();"
'				case 11
'					onLoad = "document.editForm.glCity.focus();"
'				case 12
'					onLoad = "document.editForm.glState.focus();"
'				case 13
'					onLoad = "document.editForm.glZip.focus();"
'				case 14
'					onLoad = "document.editForm.glCountry.focus();"
'			   case 10,11,12,13,14
			case 10,11,12,13,14,24,43,44,45,46,47,48,49,50,51 'Moving to these fields on the form make the error message at the top of the page not visible
				onLoad = ""
			case 32
				onLoad = "document.editForm.fpinfo.focus();"
			case 33,35,36
				onLoad = "document.editForm.preferredFPUsername.focus();"
			case 34,37
				onLoad = "document.editForm.preferredFPPassword.focus();"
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
	function chgGrp(grp) {
		var trASI=document.getElementById('grpASI');
		var tr360=document.getElementById('grp360');
		if (grp == 'grpASI') {
			trASI.style.display=''
			tr360.style.display='none';
		} else {
			tr360.style.display='';
			trASI.style.display='none'
		}
	}
	function copyGLInfo() {
		var frm = document.editForm;
		frm.billingAdd.value = frm.glAdd.value;
		frm.billingAdd2.value = frm.glAdd2.value;
		frm.billingCity.value = frm.glCity.value;
		frm.billingState.value = frm.glState.value;
		frm.billingZip.value = frm.glZip.value;
		frm.billingCountry.value = frm.glCountry.value;
	}
//-->
</script>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 250px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 80px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatSmall { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 30px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatLong { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 400px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 250px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat2 { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 75px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 400px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>">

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
	  </tr>
	  <tr>
		<td height="22" colspan="2">&nbsp;How did you learn about the <%=application("companyName")%>?</td>
	  </tr>
	  <tr>
		<td align="right" height="22"></td>
		<td class="formField"><%Call showLearnedAbout(howLearnedAbout,0)'ssi/product_functions.asp
		%></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan-1%>" valign='top'>&nbsp;Group&nbsp;Description:&nbsp;<font class="formFieldReq">*</font><br><font class='fontSmall'>(Please briefly describe the nature of this group/project)</td>
		<td><textarea class="editFormTextAreaFormat" cols="50" name="accountNotes" rows="4" maxlength='250' wrap="virtual"><%=accountNotes%></textarea></td>
	  </tr>
	</table>
	</td>
  </tr>
  <tr>
	<td colspan="<%=colspan%>">&nbsp;</td>
  </tr>

  <!--jw group type beg-->
  <tr>
	<td colspan="<%=colspan%>">
	<table class='tableStyle1itop' align='center' cellpadding='0' cellspacing='0' width='100%'>
	  <tr>
		<td height='26'>Group Type</td>
	  </tr>
	</table>	
	<table class="tableStyle2i" cellpadding="0" cellspacing="0" border="0" width="100%">
	  <tr>
		<td width="200"><img src="../images/spacer.gif" width="200" height="1"></td>
		<td width="<%=tableWidth-200%>"><img src="../images/spacer.gif" width="<%=tableWidth-200%>" height="1"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Please select your group type:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input type="radio" name="grpType" value="grpASI" onClick="chgGrp('grpASI');"<%if grpType="grpASI" then%> checked<%end if%>>ASI, OASI or ASSET&nbsp;&nbsp;&nbsp;&nbsp;<input type="radio" name="grpType" value="grp360" onClick="chgGrp('grp360');"<%if grpType="grp360" then%> checked<%end if%>>360 Focus Group</td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Type of research:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>">
<%
'		Do not use getOrderType(orderTypeID,"menu")
'		This routine displays different html
		Response.Write("<select class='editFormSelectFieldFormat' name='orderTypeID'>" & chr(10))
		Response.Write("<option value=''>- Which best describes your group?</option>" & chr(10))
		
		SQL = "SELECT orderTypes.orderTypeID, orderTypes.orderType FROM orderTypes WHERE orderTypeID <> 5 ORDER BY orderTypeID"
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
		
%>
		&nbsp;<img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="../kb/pricing_schedule.asp" class="linkMed" target='_blank'>Pricing Schedule</a></td>
	  </tr>
	</table>
	</td>
  </tr>
  <!--group type end-->

  <tr>
	<td colspan="<%=colspan%>">&nbsp;</td>
  </tr>
  <!--group details asi beg-->
  <tr id="grpASI"<%if grpType <> "grpASI" then%> style="display:none"<%end if%>>
	<td colspan="<%=colspan%>">
	<table class='tableStyle1itop' align='center' cellpadding='0' cellspacing='0' width='100%'>
	  <tr>
		<td height='26'>Group Details for ASI, OASI and ASSET</td>
	  </tr>
	</table>	
	<table class="tableStyle2i" cellpadding="0" cellspacing="0" border="0" width="100%">
	  <tr>
		<td width="200"><img src="../images/spacer.gif" width="200" height="1"></td>
		<td width="<%=tableWidth-200%>"><img src="../images/spacer.gif" width="<%=tableWidth-200%>" height="1"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Individual Inventories:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="asiUsers" value="<%=asiUsers%>" maxlength="6">&nbsp;Number of participants who will use an <b>ASI</b></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Organizational Inventories:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="oasiUsers" value="<%=oasiUsers%>" maxlength="6">&nbsp;Number of participants who will use an <b>OASI</b></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Situational Evaluations:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="assetUsers" value="<%=assetUsers%>" maxlength="6">&nbsp;Number of participants who will use an <b>ASSET</b></td>
	  </tr>
	</table>
	</td>
  </tr>
  <!--group details asi end-->

  <!--group details 360 beg-->
  <tr id="grp360"<%if grpType <> "grp360" then%> style="display:none"<%end if%>>
	<td colspan="<%=colspan%>">
	<table class='tableStyle1itop' align='center' cellpadding='0' cellspacing='0' width='100%'>
	  <tr>
		<td height='26'>Group Details for 360 Feedback</td>
	  </tr>
	</table>
	<table class="tableStyle2i" cellpadding="0" cellspacing="0" border="0" width="100%">
	  <tr>
		<td width="200"><img src="../images/spacer.gif" width="200" height="1"></td>
		<td width="<%=tableWidth-200%>"><img src="../images/spacer.gif" width="<%=tableWidth-200%>" height="1"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;360 degree Feedback:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="fp360Users" value="<%=fp360Users%>" maxlength="6">&nbsp;Number of evaluators who will take a <b>360</b> (excluding the focal person)</td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Focal Person First name:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="fpfirstName" value="<%=fpfirstName%>" maxlength="30">&nbsp;<font class="formFieldReq">* Required fields</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Focal Person Last name:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="fplastName" value="<%=fplastName%>" maxlength="30"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Focal Person Age:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="fpage" value="<%=fpage%>" maxlength="6"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Focal Person Gender:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><select class="editFormSelectFieldFormat2" name="fpgender">
		<option value="">- Select</option>
		<option value="F"<%if fpgender="F" then%> selected<%end if%>>Female</option>
		<option value="M"<%if fpgender="M" then%> selected<%end if%>>Male</option>
		</select></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Focal person username:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="preferredFPUsername" value="<%=preferredFPUsername%>" maxlength="15">&nbsp;Focal person uses for Inventory online&nbsp;&nbsp;<font class='fontSmall'>(5-15 characters)</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Focal person password:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="preferredFPPassword" value="<%=preferredFPPassword%>" maxlength="15">&nbsp;Focal person uses for Inventory online&nbsp;&nbsp;<font class='fontSmall'>(5-15 characters)</font></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan-1%>" valign='top'>&nbsp;<font class='fontSmall'>Is this focal person familiar with the Achieving Styles Model / or previously taken an Achieving Styles Inventory? Please provide relevant information.</font>&nbsp;</td>
		<td><textarea class="editFormTextAreaFormat" cols="50" name="fpinfo" rows="4" maxlength='250' wrap="virtual"><%=fpinfo%></textarea></td>
	  </tr>
	</table>
	</td>
  </tr>
  <!--group details 360 end-->
  
  <tr>
	<td colspan="<%=colspan%>">&nbsp;</td>
  </tr>
  <!--general group setup beg-->
  <tr>
	<td colspan="<%=colspan%>">
	<table class='tableStyle1itop' align='center' cellpadding='0' cellspacing='0' width='100%'>
	  <tr>
		<td height='26'>General Group Setup</td>
	  </tr>
	</table>	
	<table class="tableStyle2i" cellpadding="0" cellspacing="0" border="0" width="100%">
	  <tr>
		<td width="200"><img src="../images/spacer.gif" width="200" height="1"></td>
		<td width="<%=tableWidth-200%>"><img src="../images/spacer.gif" width="<%=tableWidth-200%>" height="1"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;View results instantly:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input type="checkbox" name="resultsAccess" value="true" <%if resultsAccess then Response.Write(" checked")%>>Yes, participants will view their results online</td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Start Date:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="dateStart" value="<%=dateStart%>" maxlength="10">&nbsp;Approximate date this group should be opened</td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;End Date:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="dateEnd" value="<%=dateEnd%>" maxlength="10">&nbsp;Approximate date this group should be closed</td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Suggested username:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="preferredUsername" value="<%=preferredUsername%>" maxlength="15">&nbsp;Participants use to take an Inventory online&nbsp;&nbsp;<font class='fontSmall'>(5-15 characters)</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Suggested password:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="preferredPassword" value="<%=preferredPassword%>" maxlength="15">&nbsp;Participants use to take an Inventory online&nbsp;&nbsp;<font class='fontSmall'>(5-15 characters)</font></td>
	  </tr>
	</table>
	</td>
  </tr>
  <!--general group setup end-->
  
  <tr>
	<td colspan="<%=colspan%>">&nbsp;</td>
  </tr>
  <!--Group Leader Address Information beg-->
  <tr>
	<td colspan="<%=colspan%>">
	<table class='tableStyle1itop' align='center' cellpadding='0' cellspacing='0' width='100%'>
	  <tr>
		<td height='26'>Group Leader Address Information</td>
	  </tr>
	</table>	
	<table class="tableStyle2i" cellpadding="0" cellspacing="0" border="0" width="100%">
	  <tr>
		<td width="200"><img src="../images/spacer.gif" width="200" height="1"></td>
		<td width="<%=tableWidth-200%>"><img src="../images/spacer.gif" width="<%=tableWidth-200%>" height="1"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Address:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="46" name="glAdd" value="<%=glAdd%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Address2:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="46" name="glAdd2" value="<%=glAdd2%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;City:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="glCity" value="<%=glCity%>" maxlength="30"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;State:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<%if glCountry=840 then
			saveShipInt=application("shipInternational")
			application("shipInternational")=false
		end if%>
		<td><% call showStates("glState",glState)%></td>
		<%if glCountry=840 then
			application("shipInternational")=saveShipInt
		end if%>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Zip code:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="20" name="glZip" value="<%=glZip%>" maxlength="20"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Country:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td><% call showCountries("glCountry",glCountry)%></td>
	  </tr>
	</table>
	</td>
  </tr>
  <!--Group Leader Address Information end-->
  
  <tr>
	<td colspan="<%=colspan%>">&nbsp;</td>
  </tr>
  <!--Billing Address Information beg-->
  <tr>
	<td colspan="<%=colspan%>">
	<table class='tableStyle1itop' align='center' cellpadding='0' cellspacing='0' width='100%'>
	  <tr>
		<td height="26">Billing Information&nbsp;&nbsp;<input type="button" name="cpyGLinfo" onClick="copyGLInfo();" value="Copy Group Leader Address Info"></td>
	  </tr>
	</table>	
	<table class="tableStyle2i" cellpadding="0" cellspacing="0" border="0" width="100%">
	  <tr>
		<td width="200"><img src="../images/spacer.gif" width="200" height="1"></td>
		<td width="<%=tableWidth-200%>"><img src="../images/spacer.gif" width="<%=tableWidth-200%>" height="1"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Bill to Organization:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="46" name="billingOrg" value="<%=billingOrg%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Bill to Person’s Name:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="46" name="billingName" value="<%=billingName%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Bill to Person’s Email:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="46" name="billingEmail" value="<%=billingEmail%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Bill to Person’s Phone Number:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="46" name="billingPhone" value="<%=billingPhone%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Bill to Address:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="46" name="billingAdd" value="<%=billingAdd%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Bill to Address2:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="46" name="billingAdd2" value="<%=billingAdd2%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Bill to City:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="billingCity" value="<%=billingCity%>" maxlength="30"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Bill to State:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<%if billingCountry=840 then
			saveShipInt=application("shipInternational")
			application("shipInternational")=false
		end if%>
		<td><% call showStates("billingState",billingState)%></td>
		<%if billingCountry=840 then
			application("shipInternational")=saveShipInt
		end if%>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Bill to Zip code:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="20" name="billingZip" value="<%=billingZip%>" maxlength="20"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Bill to Country:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td><% call showCountries("billingCountry",billingCountry)%></td>
	  </tr>
	</table>
	</td>
  </tr>
  <!--Billing Address Information end-->

  <tr>
	<td colspan="<%=colspan%>">&nbsp;</td>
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