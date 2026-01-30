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
	tableWidth = 770
	colspan = 2

	pageTitle = "Study Group Request"
	if not session("memberAccess") and not session("passAccess") then Response.Redirect("account_login.asp?task=logout")
	
	Set rsDB = Server.CreateObject("ADODB.Recordset") ' for showStates sub. and countries list

'	The session("accountType") is already set if a group leader is logged in
	if session("accountType") = "" or isNull(session("accountType")) or session("accountType") = 0 then session("accountType") = 1 ' web visitor
	
	eCode = Request.QueryString("eCode")

	if eCode = "" and session("memberAccess") then ' leader logged in
'		SQL = "SELECT account.firstName, account.lastName, account.email, accountInfo.phoneNum, accountInfo.billAdd, accountInfo.billadd2, accountInfo.billCity, "
'		SQL = SQL & " accountInfo.billState, accountInfo.billZip, accountInfo.billCountry, accountInfo.companyName, accountInfo.howLearnedAbout, "
'		SQL = SQL & " groupInfo.orderTypeID, groupInfo.asi360Users, groupInfo.aspAsi360Users, groupInfo.asi360FName, groupInfo.asi360LName, groupInfo.asi360Age, "
'		SQL = SQL & " groupInfo.asiAsp360FName, groupInfo.asiAsp360LName, groupInfo.asiAsp360Age, "
'		SQL = SQL & " groupInfo.asi360Gender, groupInfo.preferredFPUsername, groupInfo.preferredFPPassword, groupInfo.preferredUsername, groupInfo.preferredPassword,groupInfo.assetUserName,groupInfo.assetPassword, "
'		SQL = SQL & " groupInfo.asiAsp360Gender, groupInfo.asiAsp360prefFPUserName, groupInfo.asiAsp360prefFPPassword, groupInfo.asiAsp360prefUserName, groupInfo.asiAsp360prefPassword "
'		SQL = SQL & " FROM (account INNER JOIN accountInfo ON account.ID=accountInfo.ID) LEFT JOIN groupInfo "
'		SQL = SQL & " ON account.ID=groupInfo.ID WHERE account.ID = " & session("memberID")

		SQL = "SELECT account.firstName, account.lastName, account.email, accountInfo.phoneNum, accountInfo.billAdd, accountInfo.billadd2, accountInfo.billCity, "
		SQL = SQL & " accountInfo.billState, accountInfo.billZip, accountInfo.billCountry, accountInfo.companyName, accountInfo.howLearnedAbout, "
		SQL = SQL & " groupInfo.orderTypeID, groupInfo.asi360Users, groupInfo.aspAsi360Users, groupInfo.asi360FName, groupInfo.asi360LName, groupInfo.asi360Age, "
		SQL = SQL & " groupInfo.asiAsp360FName, groupInfo.asiAsp360LName, groupInfo.asiAsp360Age, "
		SQL = SQL & " groupInfo.asi360Gender, "
		SQL = SQL & " groupInfo.asiAsp360Gender "
		SQL = SQL & " FROM (records.account INNER JOIN records.accountInfo ON account.ID=accountInfo.ID) LEFT JOIN records.groupInfo "
		SQL = SQL & " ON account.ID=groupInfo.ID WHERE account.ID = " & session("memberID")

		rsDB.Open SQL, recordsConn, 0, 1
		if not rsDB.EOF and not rsDB.BOF then ' account found
			emailSent = true
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			email = rsDB("email")
			phoneNum = rsDB("phoneNum")
			billAdd = rsDB("billAdd")
			billAdd2 = rsDB("billAdd2")
			billCity = rsDB("billCity")
			billState = rsDB("billState")
			billZip = rsDB("billZip")
			billCountry = rsDB("billCountry")
			companyName = rsDB("companyName")
			howLearnedAbout = rsDB("howLearnedAbout")
			orderTypeID = rsDB("orderTypeID")
'			preferredUsername = rsDB("preferredUsername")
'			if preferredUsername=",, ,, ,, ,, ,, " then preferredUserName=""
'			preferredPassword = rsDB("preferredPassword")
'			if preferredPassword=",, ,, ,, ,, ,, " then preferredPassword=""
'			assetTaskUsername = rsDB("assetTaskUserName") & ""
'			assetTaskPassword = rsDB("assetTaskPassword") & ""
'			assetPosUsername = rsDB("assetPosUsername") & ""
'			assetPosPassword = rsDB("assetPosPassword") & ""
	'		accountNotes = rsDB("accountNotes")
	
			fp360Users = rsDB("asi360Users")
			aspFp360Users = rsDB("aspAsi360Users")

			fpfirstName = rsDB("asi360FName")
			fplastName = rsDB("asi360LName")
			fpage = rsDB("asi360Age")
			fpgender = rsDB("asi360Gender")
'			preferredFPUsername = rsDB("preferredFPUsername")
'			if preferredFPUsername=",, ,, ,, ,, ,, " then preferredFPUsername=""
'			preferredFPPassword = rsDB("preferredFPPassword")
'			if preferredFPPassword=",, ,, ,, ,, ,, " then preferredFPPassword=""

			aspfpfirstName = rsDB("asiAsp360FName")
			aspfplastName = rsDB("asiAsp360LName")
			aspfpage = rsDB("asiAsp360Age")
			aspfpgender = rsDB("asiAsp360Gender")
'			asiAsp360prefFPUserName = rsDB("asiAsp360prefFPUserName")
'			if asiAsp360prefFPUserName=",, ,, ,, ,, ,, " then asiAsp360prefFPUserName=""
'			asiAsp360prefFPPassword = rsDB("asiAsp360prefFPPassword")
'			if asiAsp360prefFPPassword=",, ,, ,, ,, ,, " then asiAsp360prefFPPassword=""
'			asiAsp360prefUserName = rsDB("asiAsp360prefUserName")
'			if asiAsp360prefUserName=",, ,, ,, ,, ,, " then asiAsp360prefUserName=""
'			asiAsp360prefPassword = rsDB("asiAsp360prefPassword")
'			if asiAsp360prefPassword=",, ,, ,, ,, ,, " then asiAsp360prefPassword=""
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
'		preferredUsername = Request.Form("suggestedUsername")
'		if preferredUsername=",, ,, ,, ,, ,, " then preferredUserName=""
'		preferredPassword = Request.Form("suggestedPassword")
'		if preferredPassword=",, ,, ,, ,, ,, " then preferredPassword=""
		
		grpType = Request.Form("grpType")
		'response.write("<br><b>grptype=" & grpTYpe & "</b>")
		asiUsers = Request.Form("asiUsers")
		aspAsiUsers = Request.Form("aspAsiUsers")
		oasiUsers = Request.Form("oasiUsers")
		aspOasiUsers = Request.Form("aspOasiUsers")
		assetTaskUsers = Request.Form("assetTaskUsers")
		assetPosUsers = Request.Form("assetPosUsers")
		if isNull(asiUsers) or asiUsers="" or not IsNumeric(asiUsers) then asiUsers=0
		if isNull(oasiUsers) or oasiUsers="" or not IsNumeric(oasiUsers) then oasiUsers=0
		if asiUsers > 0 and oasiUsers > 0 then haloEffect="y" else haloEffect="n"
		if asiUsers > 0 and aspAsiUsers > 0 then haloEffectAsi="y" else haloEffectAsi="n"
'		haloEffect = Request.Form("radHaloEffect")	
'		if isNull(haloEffect) then haloEffect = ""
'		if haloEffect <> "n" and haloEffect <> "y" then haloEffect = ""
'		doubleUsers = Request.Form("doubleUsers")
		resultsAccess = Request.Form("resultsAccess")
'		starterKit = Request.Form("starterKit")

		fp360Users = Request.Form("fp360Users")
		if isNull(fp360Users) or fp360Users = "" then fp360Users = 0 else fp360Users = cInt(fp360Users)
		aspFp360Users = Request.Form("aspFp360Users")
		if isNull(aspFp360Users) or aspFp360Users = "" then aspFp360Users = 0 else aspFp360Users = cInt(aspFp360Users)
		if fp360Users > 0 then asiUsers = 1
		if aspFp360Users > 0 then aspAsiUsers = 1

		fpfirstName = Request.Form("fpfirstName")
		fplastName = Request.Form("fplastName")
		fpage = Request.Form("fpage")
		fpgender = Request.Form("fpgender")
		fpinfo = Request.Form("fpinfo")	

		aspfpfirstName = Request.Form("aspfpfirstName")
		aspfplastName = Request.Form("aspfplastName")
		aspfpage = Request.Form("aspfpage")
		aspfpgender = Request.Form("aspfpgender")
		aspfpinfo = Request.Form("aspfpinfo")	
'		asiAsp360prefFPUserName = Request.Form("asiAsp360prefFPUserName")
'		if asiAsp360prefFPUserName=",, ,, ,, ,, ,, " then asiAsp360prefFPUserName=""
'		asiAsp360prefFPPassword = Request.Form("asiAsp360prefFPPassword")
'		if asiAsp360prefFPPassword=",, ,, ,, ,, ,, " then asiAsp360prefFPPassword=""
		
		dateStart = Request.Form("dateStart")
		dateEnd = Request.Form("dateEnd")
		
		currDate = Date()
		if ecode=21 then
			dateEndDate=dateAdd("m",1,currDate)
		else
			dateEndDate=currDate
		end if
		
		dim eText(80)' single message validation system
		eText(1) = "Please enter your first name"
		eText(2) = "Please enter a suggested username that is different<br>than the suggested password"
		eText(3) = "Please enter your last name"
		eText(4) = "Please enter an email address"
		eText(5) = "Please enter a valid email address"
		eText(6) = "Please enter 5 to 15 characters for the suggested username.<br>(Numbers and letters only)"
		eText(7) = "Please enter 5 to 15 characters for the suggested password.<br>(Numbers and letters only)"
		eText(8) = "The comments text you entered is " & eCodeInfo & " characters long.<br>Please limit it to 250 characters."
		eText(9) = "Please enter a 10 digit phone number"
		eText(10) = "Please enter your street address"'2
		eText(11) = "Please enter your city"'3
		eText(12) = "Please enter the state you live in"'4
		eText(13) = "Please enter your zip/postal code"'5
		eText(14) = "Please select the country you live in"'6
		eText(15) = "Please tell us how you learned about the " & application("companyName") & " website."
		eText(16) = "Please tell us how many ASI, OASI, ASSET, or Aspirational ASI/OASI participants you expect in this group.<br>The total value cannot be zero."
		eText(17) = "Please select the type of research that best describes how this group will be used."
		eText(18) = "There must be at least one ASI or one Aspirational ASI for each OASI or Aspirational OASI requested.<br>Please adjust the number of ASI's or OASI's requested."
		eText(19) = "Please enter the approximate date this group should be opened<br>so that participants can log in and use an Inventory online.<br>Enter the date in the format month/day/year (Example: " & currDate & ")"
		eText(20) = "Please enter a date to open this group that is in the future, not the past"
		eText(21) = "Please enter the approximate date this group should be closed.<br>The closing date must be greater than the opening date and<br>should be entered in the format month/day/year (Example: " & dateEndDate & ")." ' <br>so graphs and results can be created and provided to you
		eText(22) = "Please enter a date to close this group that is in the future<br>of the date selected for opening the group.<br>Enter the date in the format month/day/year (Example: " & currDate & ")"
		eText(23) = "Please enter a name or title for this group that is at least 10 characters long"
		eText(24) = "Please select a group type"
		eText(25) = "Please enter the number of evaluators taking a 360 or A-evaluators taking an A-360"
		eText(26) = "Please enter the focal person's first name"
		eText(27) = "Please enter the focal person's last name"
		eText(28) = "Please enter the focal person's age"
		eText(29) = "Please enter the focal person's gender"
		eText(30) = "There must be at least one evaluator taking a 360 or one A-evaluator taking an A-360"
		eText(31) = "The focal person's age must be at least 18"
		eText(32) = "The focal person relevant information text you entered is " & eCodeFpInfo & " characters long.<br>Please limit it to 250 characters."
		eText(33) = "Please enter a focal person username that is different<br>than the focal person's password."
		eText(34) = "Please enter 5 to 15 characters for the focal person's password.<br>(Numbers and letters only)"
		eText(35) = "Please enter 5 to 15 characters for the focal person's username.<br>(Numbers and letters only)"
		eText(36) = "Please do not use the same username for the focal person as the suggested username for the general group"
		eText(37) = "Please do not use the same password for the focal person as the suggested password for the general group"
		eText(38) = "Invalid suggested username and password combination. Please change your suggested username and password."
		eText(39) = "Invalid focal username and password combination. Please change your focal username and password."
		eText(40) = "Please enter a Group Description"
		eText(41) = "Please enter a suggested username"
		eText(42) = "Please enter a suggested password"
		eText(43) = "No spaces or special characters in suggested password (letters and numbers only)"
		eText(44) = "No spaces or special characters in suggested username (letters and numbers only)"
		eText(45) = "No spaces or special characters in focal person's password (letters and numbers only)"
		eText(46) = "No spaces or special characters in focal person's username (letters and numbers only)"
		eText(47) = "Please enter an evaluator username"
		eText(48) = "Please enter an evalautor password"
		eText(49) = "No spaces or special characters in evaluator password (letters and numbers only)"
		eText(50) = "No spaces or special characters in evaluator username (letters and numbers only)"
		eText(51) = "Please enter an evaluator username that is different<br>than the evaluator password."
		eText(52) = "Please enter 5 to 15 characters for the evaluator username.<br>(Numbers and letters only)"
		eText(53) = "Please enter 5 to 15 characters for the evaluator password.<br>(Numbers and letters only)"
		eText(54) = "Please do not use the same username for the focal person as the evalautor username for the general group."
		eText(55) = "Please do not use the same password for the focal person as the evalautor password for the general group."
		eText(56) = "Please enter an evalautor username"
		eText(57) = "Please enter an evalautor password"
		eText(58) = "Please enter an A-focal person username that is different<br>than the A-focal person's password."
		eText(59) = "Please enter 5 to 15 characters for the A-focal person's password.<br>(Numbers and letters only)"
		eText(60) = "Please enter 5 to 15 characters for the A-focal person's username.<br>(Numbers and letters only)"
		eText(61) = "Please do not use the same username for the A-focal person as the A-suggested username for the general group"
		eText(62) = "Please do not use the same password for the A-focal person as the A-suggested password for the general group"
		eText(63) = "Please enter an A-suggested username that is different<br>than the A-suggested password"
		eText(64) = "Please enter 5 to 15 characters for the A-suggested password.<br>(Numbers and letters only)"
		eText(65) = "Please enter 5 to 15 characters for the A-suggested username.<br>(Numbers and letters only)"
		eText(66) = "Please enter the A-focal person's first name"
		eText(67) = "Please enter the A-focal person's last name"
		eText(68) = "The focal person's age must be at least 18"
		eText(69) = "Please enter the focal person's age"
		eText(70) = "Please enter the A-focal person's gender"
		eText(71) = "The A-focal person relevant information text you entered is " & eCodeAspFpInfo & " characters long.<br>Please limit it to 250 characters."
		eText(72) = "There must be at least one A-evaluator taking an A-360"
		eText(73) = "Please enter the number of A-evaluators taking an A-360"
		eText(74) = "Please enter 5 to 15 characters for the asset username.<br>(Numbers and letters only)"
		eText(75) = "Please enter 5 to 15 characters for the asset password.<br>(Numbers and letters only)"
		eText(76) = "Please enter an asset username that is different<br>than the asset password"
		eText(77) = "Having both ASI and OASI inventories, please select Yes or No for Halo Effect Lockout"
		eText(78) = "You cannot select Yes for Halo Effect Lockout if you don't have at least one ASI and one OASI"
		eText(79) = "Having both ASI and A-ASI inventories, please select Yes or No for Halo Effect Lockout"
		eText(80) = "You cannot select Yes for Halo Effect Lockout if you don't have at least one ASI and one A-ASI"
		
		select case (eCode)
			case 1
				onLoad = "document.editForm.firstName.focus();document.editForm.firstName.select()"
'			case 2,6,44
'				onLoad = "document.editForm.suggestedUsername.focus();"
'			case 63,65
'				onLoad = "document.editForm.aspevaluatorUsername.focus();"
			case 3
				onLoad = "document.editForm.lastName.focus();"
			case 4
				onLoad = "document.editForm.email.focus();"
			case 5
				onLoad = "document.editForm.email.focus();document.editForm.email.select()"
'			case 7,43
'				onLoad = "document.editForm.suggestedPassword.focus();"
'			case 64
'				onLoad = "document.editForm.aspevaluatorPassword.focus();"
			case 8
				onLoad = "document.editForm.accountNotes.focus();"
			case 9
				onLoad = "document.editForm.phoneNum.focus();"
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
			case 72,73
				onLoad = "document.editForm.aspFp360Users.focus();"
			case 26
				onLoad = "document.editForm.fpfirstName.focus();"
			case 66
				onLoad = "document.editForm.aspfpfirstName.focus();"
			case 27
				onLoad = "document.editForm.fplastName.focus();"
			case 67
				onLoad = "document.editForm.aspfplastName.focus();"
			case 28,31
				onLoad = "document.editForm.fpage.focus();"
			case 68,69
				onLoad = "document.editForm.aspfpage.focus();"
			case 29
				onLoad = "document.editForm.fpgender.focus();"
			case 70
				onLoad = "document.editForm.aspfpgender.focus();"
			case 32
				onLoad = "document.editForm.fpinfo.focus();"
'			case 33,35,36,46
'				onLoad = "document.editForm.preferredFPUsername.focus();"
'			case 58,60,61
'				onLoad = "document.editForm.asiAsp360prefFPUserName.focus();"
'			case 34,37,45
'				onLoad = "document.editForm.preferredFPPassword.focus();"
'			case 59,62
'				onLoad = "document.editForm.asiAsp360prefFPPassword.focus();"
'			case 47,50,52,54,56
'				onLoad = "document.editForm.evaluatorUsername.focus();"
'			case 48,49,51,53,55,57
'				onLoad = "document.editForm.evaluatorPassword.focus();"
'			case 74,76
'				onLoad = "document.editForm.assetUsername.focus();"
'			case 75
'				onLoad = "document.editForm.assetUsername.focus();"
		end select

		else ' first time to page
			dateAdded = date()
			acceptOffers = true
	end if
%>
	
<!doctype html>
<html lang="en">
<head>
<!--#include virtual='/ssi/responsive/head3.asp'-->
<meta charset="utf-8" />
<title><%=application("baseTitle")%><%=pageTitle%></title>
<meta name="description" content="<%=pageTitle%> for the use of the Individual and Organizational Achieving Styles Inventories (ASI/OASI) and the Achieving Styles and Connective Leadership models">
<meta name="keywords" content="Achieving,Styles,Institute,intensive,Training,Seminar,Individual,Organizational,Achieving Styles,Inventories,ASI,OASI,Connective,Leadership,model">

<link rel="stylesheet" href="../styles.css" type="text/css">

<link rel="stylesheet" href="/Scripts/jquery/development-bundle/themes/ui-custom-cli/jquery-ui.css" /> 
<script src="/Scripts/jquery/development-bundle/ui/jquery-ui.js"></script>


<script>
    $(function() {
        $( "#dateStart" ).datepicker({
            numberOfMonths: 2,
			minDate: 0,
			showButtonPanel: true	
        });
    });
    </script>
<script>
    $(function() {
        $( "#dateEnd" ).datepicker({
            numberOfMonths: 2,
			minDate: 0,
			showButtonPanel: true
        });
    });
    </script>
    
<script language="javascript">
<!--
	function send() {
		document.editForm.submit();
	}
	function chgGrp(grp) {
		var trASI=document.getElementById('grpASI');
		var tr360=document.getElementById('grp360');
//		var trHaloEffect=document.getElementById('grpHaloEffect');
		if (grp == 'grpASI') {
			trASI.style.display='';
			tr360.style.display='none';
//			trHaloEffect.style.display='';
		} else {
			tr360.style.display='';
			trASI.style.display='none'
//			trHaloEffect.style.display='none';
		}
	}
	function checkAsset(val) {
	}
//-->
</script>

<style>
	.editFormTextFormat { width: 250px; }
	.editFormTextFormatShort { width: 80px; }
	.editFormTextFormatSmall { width: 30px; }
	.editFormTextFormatLong { width: 400px; }
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 250px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat2 { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 75px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 400px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}

.ui-widget{

}

</style>

</head>

<body onLoad="<%=onLoad%>">
<!--#include virtual='/ssi/navBarRC.asp'-->


<div style="width:792px; margin:auto;">
<table class='' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td>
	<table border="0" class='formField' cellpadding="0" cellspacing="0" width="100%">
  <tr>
    <td width="300"><img src="../images/spacer.gif" width="200" height="2"></td>
    <td width="<%=tableWidth-300%>"><img src="../images/spacer.gif" width="<%=tableWidth-300%>" height="2"></td>
  </tr><!--
  <tr>
    <td align="center" colspan="<%=colspan%>"><img src="../images/banner_inventory.gif" border="0" WIDTH="200" HEIGHT="42"></td>
  </tr>-->

<form method="post" action="<%=frameName%>_submit.asp" name="editForm" id="editForm">
<input type="hidden" name="frameName" value="<%=frameName%>"> 
<input type="hidden" name="dateAdded" value="<%=dateAdded%>"> 
<input type="hidden" name="acceptOffers" value="<%=acceptOffers%>"><!-- default -->

  <tr class="fontMed">
	<td colspan="<%=colspan%>"><%
	if eCode <> "" then
		Response.Write("<p align='center'><img src='../images/system/icon_ex.gif'>&nbsp;<b>More information is required.</b><br><font class='formFieldReq'><b>" & eText(eCode) & "</font><br>&nbsp;</p>")
		else
%>
		  <tr class="fontMed"><td colspan="<%=colspan%>"><b>Please provide the following information to request a  group</b> <!-- If you have worked with the ASI in the past <a href='account_login.asp?task=login' class='linkMed'>please log in to the Resource Center</a> and place an order for a group using the advanced group order system.--><br>&nbsp;</td></tr>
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
		<td width="250"><img src="../images/spacer.gif" width="200" height="1"></td>
		<td width="<%=tableWidth-250%>"><img src="../images/spacer.gif" width="<%=tableWidth-250%>" height="1"></td>
	  </tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">Name or title of group:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatLong" type="text" size="100" name="groupName" value="<%=groupName%>" maxlength="100"></td>
	  </tr>
	  <tr><td colspan="<%=colspan%>" style="line-height:8px;">&nbsp;</td></tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">Company name<br />associated with group:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="companyName" value="<%=companyName%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">First name:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="firstName" value="<%=firstName%>" maxlength="30">&nbsp;<font class="formFieldReq">* Required fields</font></td>
	  </tr>
	  <tr><td colspan="<%=colspan%>" style="line-height:8px;">&nbsp;</td></tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">Last name:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="lastName" value="<%=lastName%>" maxlength="30"></td>
	  </tr>
	  <tr><td colspan="<%=colspan%>" style="line-height:8px;">&nbsp;</td></tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">Email address:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="email" value="<%=email%>" maxlength="50"></td>
	  </tr>
	  <tr><td colspan="<%=colspan%>" style="line-height:8px;">&nbsp;</td></tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">Phone number:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="phoneNum" value="<%=phoneNum%>" maxlength="30"></td>
	  </tr>
<!--	  <tr>
		<td height="22" colspan="2"><p>How did you learn about the <%=application("companyName")%>?</td>
	  </tr> 
	  <tr>
		<td align="right" height="22"></td>
		<td class="formField"><%Call showLearnedAbout(howLearnedAbout,0)'ssi/product_functions.asp
		%></td>
	  </tr>-->
	  <tr><td colspan="<%=colspan%>" style="line-height:8px;">&nbsp;</td></tr>
	  <tr>
		<td colspan="<%=colSpan-1%>" valign='top' class="tableStyle2iLeftCell">Group Description:&nbsp;<font class="formFieldReq">*</font><br /><span class="formHintLight fontSmall">Please briefly describe the nature of <br>this group/project</span></td>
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
		<td width="300"><img src="../images/spacer.gif" width="200" height="1"></td>
		<td width="<%=tableWidth-300%>"><img src="../images/spacer.gif" width="<%=tableWidth-300%>" height="1"></td>
	  </tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">&nbsp;Please select your group type:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input type="radio" name="grpType" value="grpASI" onClick="chgGrp('grpASI');"<%if grpType="grpASI" then%> checked<%end if%>>		  ASI, OASI, ASSET, or Aspriational ASI/OASI<br />
		<input type="radio" name="grpType" value="grp360" onClick="chgGrp('grp360');"<%if grpType="grp360" then%> checked<%end if%>>360 Focus Group or Aspirational 360 Group
		</td>
	  </tr>
	  <tr><td colspan="<%=colspan%>" style="line-height:8px;">&nbsp;</td></tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">&nbsp;Type of group:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>">
<%
'		Do not use getOrderType(orderTypeID,"menu")
'		This routine displays different html
		Response.Write("<select class='editFormSelectFieldFormat' name='orderTypeID'>" & chr(10))
		Response.Write("<option value=''>- Which best describes your group?</option>" & chr(10))
		
'		SQL = "SELECT orderTypes.orderTypeID, orderTypes.orderType FROM orderTypes WHERE orderTypeID <> 4 AND orderTypeID <> 5 AND orderTypeID <> 6 ORDER BY orderTypeID"
		SQL = "SELECT orderTypes.orderTypeID, orderTypes.orderType FROM records.orderTypes WHERE orderTypeID <> 5 ORDER BY orderTypeID"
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
		<td height='26'>Group Details for ASI, OASI, ASSET, and Aspirational ASI/OASI</td>
	  </tr>
	</table>	
	<table class="tableStyle2i" cellpadding="0" cellspacing="0" border="0" width="100%">
	  <tr>
		<td width="280"><img src="../images/spacer.gif" width="200" height="1"></td>
		<td width="<%=tableWidth-300%>"><img src="../images/spacer.gif" width="<%=tableWidth-300%>" height="1"></td>
	  </tr>
	  <tr>
	    <td height="22" colspan="2" align="left"><span class="formHintLight">Enter the number of <strong>expected</strong> participants for each Assessment type you wish to use. If you do not wish to use a particular Assessment type, leave it blank.</span></td>
	    </tr>
	  <tr>
		<td height="22" align="right">Individual Assessments:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="asiUsers" value="<%=asiUsers%>" maxlength="6">
		<span class="formHintLight"> # of expected participants who will use an <b>ASI</b></span></td>
	  </tr>
	  <tr>
		<td height="22" align="right">Organizational Assessments:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="oasiUsers" value="<%=oasiUsers%>" maxlength="6">
		<span class="formHintLight"> # of expected participants who will use an <b>OASI</b></span></td>
	  </tr>
	  <tr>
		<td height="22" align="right">Aspirational Individual Assessments: </td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="aspAsiUsers" value="<%=aspAsiUsers%>" maxlength="6">
		<span class="formHintLight"> # of expected participants who will use an <b>Aspirational ASI</b></span></td>
	  </tr>
	  <tr>
		<td height="22" align="right">Aspirational Organizational Assessments: </td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="aspOasiUsers" value="<%=aspOasiUsers%>" maxlength="6">
		<span class="formHintLight"> # of expected participants who will use an <b>Aspirational OASI</b></span></td>
	  </tr>
<!--	  <tr>
		<td height="22">&nbsp;Situational Evaluations:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="assetUsers" value="<%=assetUsers%>" maxlength="6" onchange="checkAsset(this.value);">&nbsp;Number of participants who will use an <b>ASSET</b></td>
	  </tr>-->
	  <tr>
		<td height="22" align="right">ASSET-T Evaluations:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="assetTaskUsers" value="<%=assetTaskUsers%>" maxlength="6">
		  <span class="formHintLight"> # of expected <b>ASSET-T</b> assessments</span></td>
	  </tr>
	  <tr>
		<td height="22" align="right">ASSET-P Evaluations:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="assetPosUsers" value="<%=assetPosUsers%>" maxlength="6">
		  <span class="formHintLight"> # of expected <b>ASSET-P</b> assessments</span></td>
	  </tr>
<!--	  <tr>
		<td height="22">&nbsp;Suggested username:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="suggestedUsername" value="<%=preferredUsername%>" maxlength="15">&nbsp;Inventory Participants use&nbsp;&nbsp;<font class='fontSmall'>(5-15 letters and numbers only)</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Suggested password:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="suggestedPassword" value="<%=preferredPassword%>" maxlength="15">&nbsp;Inventory Participants use&nbsp;&nbsp;<font class='fontSmall'>(5-15 letters and numbers only)</font></td>
	  </tr>-->
<!--	  <tr id="assetUsernametr"<%if assetUsers <= 0 then%> style="display:none"<%end if%>>
		<td height="22">&nbsp;Asset username:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="assetUsername" value="<%=assetUsername%>" maxlength="15">&nbsp;Asset Participants use&nbsp;&nbsp;<font class='fontSmall'>(5-15 letters and numbers only)</font></td>
	  </tr>
	  <tr id="assetPasswordtr"<%if assetUsers <= 0 then%> style="display:none"<%end if%>>
		<td height="22">&nbsp;Asset password:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="assetPassword" value="<%=assetPassword%>" maxlength="15">&nbsp;Asset Participants use&nbsp;&nbsp;<font class='fontSmall'>(5-15 letters and numbers only)</font></td>
	  </tr>-->
	</table>
	</td>
  </tr>
  <!--group details asi end-->

  <!--group details 360 beg and A-360 beg-->
  <tr id="grp360"<%if grpType <> "grp360" then%> style="display:none"<%end if%>>
	<td colspan="<%=colspan%>">
	<table class='tableStyle1itop' align='center' cellpadding='0' cellspacing='0' width='100%'>
	  <tr>
		<td height='26'>Group Details for 360 Feedback and Aspirational 360 Feedback</td>
	  </tr>
	</table>
	
  <!--group details 360 beg-->
	<table class="tableStyle2i" cellpadding="0" cellspacing="0" border="0" width="100%">
<!--	  <tr>
		<td width="200"><img src="../images/spacer.gif" width="200" height="1"></td>
		<td width="<%=tableWidth-300%>"><img src="../images/spacer.gif" width="<%=tableWidth-300%>" height="1"></td>
	  </tr>
-->
	  <tr>
		<td height='26' colspan="<%=colspan-1%>"><b>&nbsp;360 Feedback</b></td>
	  </tr>
	  <tr>
		<td height="22" width="300">&nbsp;360 degree Feedback:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>" width="<%=tableWidth-300%>"><input class="editFormTextFormatSmall" type="text" size="4" name="fp360Users" value="<%=fp360Users%>" maxlength="6">&nbsp;# evaluators taking <b>360</b> (excluding focal person)</td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Focal person First name:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="fpfirstName" value="<%=fpfirstName%>" maxlength="30"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Focal person Last name:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="fplastName" value="<%=fplastName%>" maxlength="30"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Focal person Age:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="fpage" value="<%=fpage%>" maxlength="6"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Focal person Gender:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><select class="editFormSelectFieldFormat2" name="fpgender">
		<option value="">- Select</option>
		<option value="F"<%if fpgender="F" then%> selected<%end if%>>Female</option>
		<option value="M"<%if fpgender="M" then%> selected<%end if%>>Male</option>
		</select></td>
	  </tr>
<!--	  <tr>
		<td height="22">&nbsp;Focal person username:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="preferredFPUsername" value="<%=preferredFPUsername%>" maxlength="15">&nbsp;360 Focal person&nbsp;&nbsp;<font class='fontSmall'>(5-15 letters or numbers only)</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Focal person password:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="preferredFPPassword" value="<%=preferredFPPassword%>" maxlength="15">&nbsp;360 Focal password&nbsp;&nbsp;<font class='fontSmall'>(5-15 letters or numbers only)</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Evaluator username:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="evaluatorUsername" value="<%=preferredUsername%>" maxlength="15">&nbsp;360 Evaluators&nbsp;&nbsp;<font class='fontSmall'>(5-15 letters or numbers only)</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Evaluator password:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="evaluatorPassword" value="<%=preferredPassword%>" maxlength="15">&nbsp;360 Evaluators password&nbsp;&nbsp;<font class='fontSmall'>(5-15 letters or numbers only)</font></td>
	  </tr>-->
	  <tr>
		<td colspan="<%=colSpan-1%>" valign='top' style="padding:0px 3px 0px 5px;"><font class='fontSmall'>Is the focal person familiar with the Achieving Styles Model / or previously taken an Achieving Styles Inventory? Please provide relevant information.</font>&nbsp;</td>
		<td><textarea class="editFormTextAreaFormat" cols="50" name="fpinfo" rows="4" maxlength='250' wrap="virtual"><%=fpinfo%></textarea></td>
	  </tr>
	  <tr><td height="22" colspan="2">&nbsp;<font class="formFieldReq">* Required fields</font></td></tr>
	  <!--<tr>
		<td><img src="../images/spacer.gif" width="300" height="1"></td>
		<td><img src="../images/spacer.gif" width="<%=tableWidth-300%>" height="1"></td>
	  </tr>-->
	</table>
  <!--group details 360 end-->

  <!--group details A-360 beg-->
	<table class="tableStyle2i" cellpadding="0" cellspacing="0" border="0" width="100%">
	  <tr>
		<td height='26' colspan="<%=colspan-1%>"><b>&nbsp;Aspirational 360 Feedback</b></td>
	  </tr>
	  <tr>
		<td height="22" width="300">&nbsp;A-360 degree Feedback:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>" width="<%=tableWidth-300%>"><input class="editFormTextFormatSmall" type="text" size="4" name="aspFp360Users" value="<%=aspFp360Users%>" maxlength="6">&nbsp;# evaluators taking <b>A-360</b> (excluding focal person)</td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;A-Focal person First name:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="aspfpfirstName" value="<%=aspfpfirstName%>" maxlength="30"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;A-Focal person Last name:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="aspfplastName" value="<%=aspfplastName%>" maxlength="30"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;A-Focal person Age:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatSmall" type="text" size="4" name="aspfpage" value="<%=aspfpage%>" maxlength="6"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;A-Focal person Gender:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><select class="editFormSelectFieldFormat2" name="aspfpgender">
		<option value="">- Select</option>
		<option value="F"<%if aspfpgender="F" then%> selected<%end if%>>Female</option>
		<option value="M"<%if aspfpgender="M" then%> selected<%end if%>>Male</option>
		</select></td>
	  </tr>
<!--	  <tr>
		<td height="22">&nbsp;A-Focal person username:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="asiAsp360prefFPUserName" value="<%=asiAsp360prefFPUserName%>" maxlength="15">&nbsp;360 Focal person&nbsp;&nbsp;<font class='fontSmall'>(5-15 letters or numbers only)</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;A-Focal person password:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="asiAsp360prefFPPassword" value="<%=asiAsp360prefFPPassword%>" maxlength="15">&nbsp;360 Focal password&nbsp;&nbsp;<font class='fontSmall'>(5-15 letters or numbers only)</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;A-Evaluator username:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="aspevaluatorUsername" value="<%=asiAsp360prefUserName%>" maxlength="15">&nbsp;360 Evaluators&nbsp;&nbsp;<font class='fontSmall'>(5-15 letters or numbers only)</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;A-Evaluator password:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormatShort" type="text" size="10" name="aspevaluatorPassword" value="<%=asiAsp360prefPassword%>" maxlength="15">&nbsp;360 Evaluators password&nbsp;&nbsp;<font class='fontSmall'>(5-15 letters or numbers only)</font></td>
	  </tr>-->
	  <tr>
		<td colspan="<%=colSpan-1%>" valign='top' style="padding:0px 3px 0px 5px;"><font class='fontSmall'>Is the A-focal person familiar with the Achieving Styles Model / or previously taken an Achieving Styles Inventory? Please provide relevant information.</font>&nbsp;</td>
		<td><textarea class="editFormTextAreaFormat" cols="50" name="aspfpinfo" rows="4" maxlength='250' wrap="virtual"><%=aspfpinfo%></textarea></td>
	  </tr>
	  <tr><td height="26" colspan="2">&nbsp;<font class="formFieldReq fontsmall">* Required fields</font></td></tr>
	</table>
  <!--group details A-360 end-->
	
	</td>
  </tr>
  <!--group details 360 and A-360 end-->
  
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
		<td width="250"><img src="../images/spacer.gif" width="200" height="1"></td>
		<td width="<%=tableWidth-250%>"><img src="../images/spacer.gif" width="<%=tableWidth-250%>" height="1"></td>
	  </tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">&nbsp;View results instantly:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input type="checkbox" name="resultsAccess" value="true" <%if resultsAccess then Response.Write(" checked")%>>Yes, participants will view their results online</td>
	  </tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">&nbsp;Start Date:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input name="dateStart" type="text" class="editFormTextFormatShort"  value="<%=dateStart%>" id="dateStart" size="10" maxlength="10" readonly>&nbsp;Approximate date this group should be opened</td>
	  </tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">&nbsp;End Date:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>">
        <input class="editFormTextFormatShort" type="text" size="10" name="dateEnd" value="<%=dateEnd%>" id="dateEnd" maxlength="10" readonly>&nbsp;Approximate date this group should be closed</td>
	  </tr>
	  <!--
	  <tr id="grpHaloEffect"<%if grpType="grp360" then%> style="display:none;"<%end if%>>
		<td height="22">&nbsp;Halo Effect OASI Lockout?&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input type="radio" name="radHaloEffect" value="y"<%if haloEffect="y" then%> checked<%end if%>>Yes
		&nbsp;<input type="radio" name="radHaloEffect" value="n"<%if haloEffect="n" then%> checked<%end if%>>No</td>
	  </tr>
	  <tr id="grpHaloEffectAsi"<%if grpType="grp360" then%> style="display:none;"<%end if%>>
		<td height="22">&nbsp;Halo Effect A-ASI Lockout?&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colspan-1%>"><input type="radio" name="radHaloEffectAsi" value="y"<%if haloEffectAsi="y" then%> checked<%end if%>>Yes
		&nbsp;<input type="radio" name="radHaloEffectAsi" value="n"<%if haloEffectAsi="n" then%> checked<%end if%>>No</td>
	  </tr>
	  -->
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
		<td width="250"><img src="../images/spacer.gif" width="200" height="1"></td>
		<td width="<%=tableWidth-250%>"><img src="../images/spacer.gif" width="<%=tableWidth-250%>" height="1"></td>
	  </tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">&nbsp;Address:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="46" name="billAdd" value="<%=billAdd%>" maxlength="50"></td>
	  </tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">&nbsp;Address line 2:&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="46" name="billAdd2" value="<%=billAdd2%>" maxlength="50"></td>
	  </tr>
	  <tr>

		<td height="22" class="tableStyle2iLeftCell">&nbsp;City:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="30" name="billCity" value="<%=billCity%>" maxlength="30"></td>
	  </tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">&nbsp;State:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<%billCountry=billCountry & ""
		if billCountry="840" or billCountry="" then
			saveShipInt=application("shipInternational")
			application("shipInternational")=false
		end if%>
		
		<td>
		
		<div id="stateSelectDiv"><% call showStatesV2("billState",billState)%></div>
		<div id="stateTextDiv"><input type="text" name="billState" id="billStateText"></div>
		
		</td>

		<%if billCountry="840" or billCountry="" then
			application("shipInternational")=saveShipInt
		end if%>
	  </tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">&nbsp;Zip/Postal code:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
		<td colspan="<%=colspan-1%>"><input class="editFormTextFormat" type="text" size="20" name="billZip" value="<%=billZip%>" maxlength="20"></td>
	  </tr>
	  <tr>
		<td height="22" class="tableStyle2iLeftCell">&nbsp;Country:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>	
		<td>
		<div><% call showCountriesV2("billCountry",billCountry, "billCountryInput")%></div>
		</td>
	  </tr>
	</table>
	</td>
  </tr>
  <!--Group Leader Address Information end-->

  <tr>
	<td colspan="<%=colspan%>">&nbsp;</td>
  </tr>
</table>
<div align="center">&nbsp;
<%if eCode <> "" then
	Response.Write("<img src='../images/system/icon_ex.gif'>&nbsp;<b>More information is required.</b><br><font class='formFieldReq'><b>" & eText(eCode) & "</font><br>&nbsp;")
end if%>
<br><input class="submit" type="submit" value="Request a New Group" id="submit1" name="submit1">
</div>
</form>

<script language="javascript"><!--
	function changeStateName() {
		document.editForm.billState.value="";
	}
	document.editForm.billCountry.addEventListener(
		'change',
		function() {changeStateName();},
		false
	);	
--></script>


<script>

function billStateSelectEnable() {
		var bSS1 = $("#stateTextDiv").hide(0);
		var bSS2 = $("#billStateText").attr("disabled", "disabled");
		var bSS3 = $("#stateSelectDiv").show(0);
		var bSS4 = $("#billStateSelect").removeAttr("disabled", "disabled");
		var billStateSelectEnable = bSS1 + bSS2 + bSS3 + bSS4;
}
function billStateTextEnable() {
		var bST1 = $("#stateSelectDiv").hide(0);
		var bST2 = $("#billStateSelect").attr("disabled", "disabled");
		var bST3 = $("#stateTextDiv").show(0);
		var bST4 = $("#billStateText").removeAttr("disabled");
		var billStateTextEnable = bST1 + bST2 + bST3 + bST4;
}

	$( document ).ready(function() {
		var countryStatus = $( "#billCountryInputID" ).val();


		if (countryStatus == "840" || countryStatus == ""){
			billStateSelectEnable();
		} else {
			billStateTextEnable();	
		}

		$( ".billCountryInput" ).change(function() {
			var countryFieldType = $( this ).val();
			if (countryFieldType == "840" || countryFieldType == "") { // 840 is the US country code
				billStateSelectEnable();
			} else {
				billStateTextEnable();
			}
		});
	});		
</script>
<!--#include virtual='/ssi/responsive/footer.asp'-->

</body>
</html>
<%
	set rsDB = nothing
%>