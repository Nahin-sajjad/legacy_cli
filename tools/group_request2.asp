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
			companyName = rsDB("companyName")
			'orderTypeID = rsDB("orderTypeID")
	
			fp360Users = rsDB("asi360Users")
			aspFp360Users = rsDB("aspAsi360Users")

			fpfirstName = rsDB("asi360FName")
			fplastName = rsDB("asi360LName")
			fpage = rsDB("asi360Age")
			fpgender = rsDB("asi360Gender")

			aspfpfirstName = rsDB("asiAsp360FName")
			aspfplastName = rsDB("asiAsp360LName")
			aspfpage = rsDB("asiAsp360Age")
			aspfpgender = rsDB("asiAsp360Gender")
		end if
		rsDB.close		
	end if
	
	currDate = Date()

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

<script src="https://cdnjs.cloudflare.com/ajax/libs/1000hz-bootstrap-validator/0.11.9/validator.min.js"></script>

<script src="../Scripts/bootstrap-datepicker/js/bootstrap-datepicker.js"></script>
<link href="../Scripts/bootstrap-datepicker/css/bootstrap-datepicker.min.css" rel="stylesheet">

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
<style type="text/css">
.help{
	line-height: 1.0em;
	margin-top:1px;
}	


</style>
</head>

<body onLoad="<%=onLoad%>">
<!--#include virtual='/ssi/navBarRC.asp'-->
<div class="container">
  <div class="jumbotron">
    <h1>Open a New Group</h1> 
    <p>Fill out this form to open a new group. Once submitted, your new group will immediately be ready to begin collecting Assessments.</p> 
  </div>
 
	<%
	if eCode <> "" then
		Response.Write("<p align='center'><img src='../images/system/icon_ex.gif'>&nbsp;<b>More information is required.</b><br><font class='formFieldReq'><b>" & eText(eCode) & "</font><br>&nbsp;</p>")
		else
%>

<%
	end if 
%>

<%if eCode <> "" then
	Response.Write("<img src='../images/system/icon_ex.gif'>&nbsp;<b>More information is required.</b><br><font class='formFieldReq'><b>" & eText(eCode) & "</font><br>&nbsp;")
end if%>


<form method="post" role="form" action="<%=frameName%>_submit2.asp" name="editForm" id="editForm">
<input type="hidden" name="frameName" value="<%=frameName%>"> 
<input type="hidden" name="dateAdded" value="<%=dateAdded%>"> 
<input type="hidden" name="acceptOffers" value="<%=acceptOffers%>"><!-- default -->
<div class="row">
<div class="col-sm-7">
	<div class="row">
		<div class="col-sm-12">
			<div class="form-group has-feedback">
			<label for="inputName" class="control-label">Name or Title of Group <span class="btn-link" data-toggle="popover" data-trigger="hover" title="Group name" data-content="Please enter the name or title of the group.</br><br />Exmple: Middle Managers at XYZ Corp." data-html="true" data-placement="auto"><span class='glyphicon glyphicon-info-sign'></span></span></label>
			<input type="text" name="groupName" class="form-control" id="groupName" value="<%=groupName%>" maxlength="100" required data-minlength="10" data-error="Minimum 10 characters" tabindex="1">
			<span class="glyphicon form-control-feedback" aria-hidden="true"></span>
			<div class="help-block with-errors"></div>
			</div>
		 </div>
	</div>
	<div class="row">
		<div class="col-sm-12">
		  <div class="form-group has-feedback">
		    <label for="inputName" class="control-label">Organization Name Associated with Group <span class="btn-link" data-toggle="popover" data-trigger="hover" title="Company name" data-content="Enter the name of the company/group/organization for which you will be administering the Assessments.<br /><br />Examples: XYZ Corporation / Cal State Business Management Class #265 " data-html="true" data-placement="auto"><span class='glyphicon glyphicon-info-sign'></span></span></label>
		    <input type="text" class="form-control" name="companyName" value="<%=companyName%>" maxlength="50" tabindex="2" required data-minlength="3">
		    <span class="glyphicon form-control-feedback" aria-hidden="true"></span>
		  </div>
		</div>
	</div>
	<div class="row">
		<div class="col-sm-12">
		  <div class="form-group has-feedback">
		    <label for="inputName" class="control-label">Group Description <span class="btn-link" data-toggle="popover" data-trigger="hover" title="Group Description" data-content="Please briefly describe the nature of this group/project.<br /><br />Example: I plan on performing an analysis of middle managers at XYZ Company to understand better the relationship between them and their subordinates. This group will represent the middle managers." data-html="true" data-placement="auto"><span class='glyphicon glyphicon-info-sign'></span></span></label>
		    <textarea type="textarea" class="form-control" name="accountNotes"  required data-minlength="30" maxlength="250" data-error="Please enter between 30 - 250 characters" tabindex="3"><%=accountNotes%></textarea>
		    <span class="glyphicon form-control-feedback" aria-hidden="true"></span>
		    <div class="help-block with-errors"></div>
		  </div>
	  </div>
	</div>
</div>
<div class="col-sm-offset-1 col-sm-4">
	<div class="form-group">
	<label for="resultsAccess" class="control-label">View Results Instantly
	<span data-toggle="popover" data-trigger="hover" title="Results Viewing" data-content="Should your participants be able to view their Assessment results instantly? If not, they will not be able to see their results unless you provide them with a hard copy or enable their access at a later time.<br /><br />This setting does not apply to 360 group evaluators/aspirational evaluators.<br /><br /><strong>You can change this setting later from within the Resource Center.</strong>" data-html="true" data-placement="auto" class="btn-link"><span class='glyphicon glyphicon-info-sign'></span></span></label>     
	<div class="checkbox">
	  <label>
	    <input type="checkbox" name="resultsAccess" value="true" tabindex="4">
	    Yes, participants will view their results online
	  </label>
	  <div class="help-block with-errors"></div>
	</div>
	</div>

	<div class="form-group has-feedback">
	<label for="inputName" class="control-label">Group Rate: which best describes your group?</label>
	<div class="form-inline row">
		<div class="form-group col-sm-6">
		    <select class="form-control" id="orderTypeID" name="orderTypeID" tabindex="5" required>
		    <option value=""></option>

	<%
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
	%>
			    </select>
			</div>
		</div>
	<span class="glyphicon form-control-feedback" aria-hidden="true"></span>
	<div class="help-block with-errors"></div>
	</div>


	<div class="form-group has-feedback">
	<label for="inputName" class="control-label">End Date <span class="btn-link" data-toggle="popover" data-trigger="hover" title="End date" data-content="Your group will automatically close on this date, which means it will no longer be able to receive Assessments.<br /><br /><strong>You can change this date in the Resource Center.</strong>" data-html="true" data-placement="auto"><span class='glyphicon glyphicon-info-sign'></span></span></label>
	<div class='input-group date form-group has-feedback input-append' id="dp" style="clear: none;">
	    <input type='text' class="form-control" value="<%=dateEndText%>" tabindex="6" name="dateEnd" id="dateEnd" readonly style='background-color: #fff;cursor: pointer; width:50%;' required data-minlength="8" />
	    <span class="input-group-addon add-on pull-left" style="width: 40px; ">
	        <i class="glyphicon glyphicon-calendar" id="calendarIcon"></i>
	    </span>
	</div>
	<span class="glyphicon form-control-feedback" aria-hidden="true"></span>
	<div class="help-block with-errors"></div>
	</div>	
</div>
</div>
	<div class="form-group">
		<label for="underwear" class="control-label">Group Type 
		<span class="btn-link" data-toggle="popover" data-trigger="hover" title="Group Types" data-content="There are two types of groups: Standard and 360.<br /><br />A Standard group consists of at least one of the following: ASI, OASI, ASSET, Aspriational ASI, or Aspriational ASI OASI.<br /><br />A 360 group contains a focal person and one or more evaluators." data-html="true" data-placement="auto"><span class='glyphicon glyphicon-info-sign'></span></span></label> 
		<div class="radio">
		  <label>
		    <input type="radio" name="grpType" id="grpTypeASI" value="grpASI" tabindex="7" onClick="chgGrp('grpASI');"<%if grpType="grpASI" then%> checked<%end if%> required>
		    Standard (ASI, OASI, ASSET, or Aspriational ASI/OASI)
		  </label>
		</div>
		<div class="radio">
		  <label>
		    <input type="radio" name="grpType" id="grpType360" value="grp360" tabindex="8" onClick="chgGrp('grp360');"<%if grpType="grp360" then%> checked<%end if%> required>
		    360 (360 Focus Group or Aspirational 360 Group)
		  </label>
		</div>
	</div>

<div id="grpASI"<%if grpType <> "grpASI" then%> style="display:none"<%end if%>>
	<div class="row">
		<div class="col-sm-8">
			<div class="panel panel-default">
				<div class="panel-heading">Standard Assessment Type (ASI, OASI, ASSET, or Aspriational ASI/OASI)</div>
					<div class="panel-body">	
					    <div class="form-group">
							<label class="col-sm-12">Expected number of participants
						    <a href="#" data-toggle="popover" data-trigger="hover" title="Expected" data-content="Please enter the expected number of participants for each Assessment. If you do not wish to use a particular Assessment type, leave it blank." data-html="true" data-placement="auto"><span class='glyphicon glyphicon-info-sign'></span></a>
								<div class="form-group">
									<input type="hidden" id="grpTypeStdExpTotal" class="form-control" data-minlength="1" data-error="Please put in at least one expected participant for this group" required>
									<span class="glyphicon form-control-feedback" aria-hidden="true"></span>
									<div class="help-block with-errors text-left"></div>							
								</div>
						    </label>
						</div>

					    <div class="col-sm-2"><input type="number" name="asiUsers" class="form-control text-center groupCountStd" maxlength="6" tabindex="9"><div class="help text-center">ASI</div></div>
					    <div class="col-sm-2"><input type="number" name="oasiUsers" class="form-control text-center groupCountStd" maxlength="6" tabindex="10"><div class="help text-center">OASI</div></div>
					    <div class="col-sm-2"><input type="number" name="aspAsiUsers" class="form-control text-center groupCountStd" maxlength="6" tabindex="11"><div class="help text-center">A-ASI</div></div>
					    <div class="col-sm-2"><input type="number" name="aspOasiUsers" class="form-control text-center groupCountStd" maxlength="6" tabindex="12"><div class="help text-center">A-OASI</div></div>
					    <div class="col-sm-2"><input type="number" name="assetPosUsers" class="form-control text-center groupCountStd" maxlength="6" tabindex="13"><div class="help text-center">ASSET Position</div></div>
					    <div class="col-sm-2"><input type="number" name="assetTaskUsers" class="form-control text-center groupCountStd" maxlength="6" tabindex="14"><div class="help text-center">ASSET Task</div></div>
					    
					</div>
				</div>
			</div>
		</div>
	</div>

<div id="grp360"<%if grpType <> "grp360" then%> style="display:none"<%end if%>>
	<div class="row">
		<div class="col-sm-6">
			<div class="panel panel-default">
				<div class="panel-heading">
					<div class="checkbox">
						<div class="form-group">
							<label>
								<input type="checkbox" class="grpType360Selector" name="grpType360Chkbx" id="grpType360Chkbx" value="1" tabindex="4" data-error="You have chosen a 360 group type; therefore, you must check this box and/or the Aspirational 360 Focus Group box to proceed." required>360 Focus Group
							</label>
							<div class="help-block with-errors"></div>
						</div>
					</div>
				</div>
				<div class="panel-body panel-body-13EF hidden">
					<div class="row">
					    <div class="form-group">
							<label class="col-sm-12">Expected number of participants
						    <a href="#" data-toggle="popover" data-trigger="hover" title="Expected" data-content="Please enter the expected number of evaluators for this Assessment." data-html="true" data-placement="auto"><span class='glyphicon glyphicon-info-sign'></span></a>
						    </label>
						</div>
					</div>

					<div class="row">
						<div class="col-sm-3"><input type="text" class="form-control text-center" value="1" readonly><div class="help text-center">ASI</div></div>
						<div class="col-sm-3"><div class="form-group"><input type="number" name="fp360Users" id="fp360Users" class="form-control text-center groupCount360 requiredFor360" tabindex="15" required><div class="help text-center">Evaluators</div></div></div>
					</div>

					<div class="row" style="margin-top:20px;">
					    <div class="form-group">
							<label class="col-sm-12">Focal Person Info
						    <a href="#" data-toggle="popover" data-trigger="hover" title="Expected" data-content="Please enter the expected number of participants for each Assessment." data-html="true" data-placement="auto"><span class='glyphicon glyphicon-info-sign'></span></a></label>
						</div>
					</div>

					<div class="row">
						<div class="col-sm-4">
							<div class="form-group">
								<select name="fpgender" tabindex="16" class="form-control requiredFor360" required>
								<option value=""></option>
								<option value="F"<%if fpgender="F" then%> selected<%end if%>>Female</option>
								<option value="M"<%if fpgender="M" then%> selected<%end if%>>Male</option>
								</select>
								<div class="help text-left">Gender</div>
							</div>
						</div>
						<div class="col-sm-4"><div class="form-group"><input type="text" name="fpfirstName" id="fpfirstName" tabindex="17" maxlength="30" class="form-control requiredFor360" data-minlength="1" required><div class="help text-left">First name</div></div></div>
						<div class="col-sm-4"><div class="form-group"><input type="text" name="fplastName" id="fplastName" tabindex="18" maxlength="30" class="form-control requiredFor360" data-minlength="1" required><div class="help text-left">Last name</div></div></div>
					</div>

					<div class="row" style="margin-top:20px;">
					    <div class="form-group">
							<label class="col-sm-12">Is the focal person familiar with the Achieving Styles Model / or has previously taken an Achieving Styles Inventory? Please provide relevant information.
								<textarea type="textarea" name="fpinfo" tabindex="19" class="form-control" id="inputName"></textarea>			
							</label>
						</div>
					</div>
				</div>
			</div>
		</div>
		<div class="col-sm-6">
			<div class="panel panel-default">
				<div class="panel-heading">
					<div class="checkbox">
						<div class="form-group">
							<label>
								<input type="checkbox" class="grpType360Selector" name="grpTypeAsp360Chkbx" id="grpTypeAsp360Chkbx" value="1" tabindex="4" required data-error="You have chosen a 360 group type; therefore, you must check this box and/or the 360 Focus Group box to proceed.">Aspirational 360 Focus Group
							</label>
							<div class="help-block with-errors"></div>
						</div>
					</div>
				</div>
				<div class="panel-body panel-body-13AEF hidden">

					<div class="row">
					    <div class="form-group">
							<label class="col-sm-12">Expected number of participants
						    <a href="#" data-toggle="popover" data-trigger="hover" title="Expected" data-content="Please enter the expected number of aspirational evaluators for this Assessment. If you do not wish to use this particular Assessment, leave it blank or 0" data-html="true" data-placement="auto"><span class='glyphicon glyphicon-info-sign'></span></a></label>
						</div>
					</div>

					<div class="row">
						<div class="col-sm-3"><input type="text" class="form-control text-center" value="1" readonly><div class="help text-center">A-ASI</div></div>
						<div class="col-sm-3"><div class="form-group"><input type="number" name="aspFp360Users" id="aspFp360Users" class="form-control text-center groupCount360 requiredForAsp360" tabindex="20" required><div class="help text-center">A-Evaluators</div></div></div>
					</div>

					<div class="row" style="margin-top:20px;">
					    <div class="form-group">
							<label class="col-sm-12">Aspirational Focal Person Info
						    <a href="#" data-toggle="popover" data-trigger="hover" title="Expected" data-content="Please enter the expected number of participants for each Assessment. If you do not wish to use a particular Assessment type, leave it blank or 0" data-html="true" data-placement="auto"><span class='glyphicon glyphicon-info-sign'></span></a></label>
						</div>
					</div>

					<div class="row">
						<div class="col-sm-4">
							<div class="form-group">
								<select name="aspfpgender" tabindex="16" class="form-control requiredForAsp360" required>
								<option value=""></option>
								<option value="F"<%if fpgender="F" then%> selected<%end if%>>Female</option>
								<option value="M"<%if fpgender="M" then%> selected<%end if%>>Male</option>
								</select>
								<div class="help text-left">Gender</div>
							</div>
						</div>
						<div class="col-sm-4"><div class="form-group"><input type="text" name="aspfpfirstName" id="aspfpfirstName" tabindex="17" maxlength="30" class="form-control requiredForAsp360" data-minlength="1" required><div class="help text-left">First name</div></div></div>
						<div class="col-sm-4"><div class="form-group"><input type="text" name="aspfplastName" id="aspfplastName" tabindex="18" maxlength="30" class="form-control requiredForAsp360" data-minlength="1" required><div class="help text-left">Last name</div></div></div>
					</div>


					<div class="row" style="margin-top:20px;">
					    <div class="form-group">
							<label class="col-sm-12">Is the aspirational focal person familiar with the Achieving Styles Model / or has previously taken an Achieving Styles Inventory? Please provide relevant information.
								<textarea type="textarea" name="aspfpinfo" class="form-control" id="aspfpinfo" tabindex="24"></textarea>
							</label>
						</div>
					</div>
				</div>
			</div>
		</div>
	</div>
</div>
<div class="row">
	<div class="col-sm-12 text-center">
		<div class="form-group"><button type="submit" id="btnSubmit" class="btn btn-primary btn-lg" value="Request a New Group" tabindex="25" data-loading-text="<i class='fa fa-circle-o-notch fa-spin'></i> Processing">Create New Group</button></div>
	<hr>
	</div>
</div>	
</form>

<!--#include virtual='/ssi/responsive/footer.asp'-->

<script type="text/javascript">
$(document).ready(function(){
	$(".navPages").removeClass("active");
	$("#navCNG").addClass("active");

	$('[data-toggle="popover"]').popover();
	$('#editForm').validator();

	$('#editForm').validator().on('submit', function (e) {
	  if (e.isDefaultPrevented()) {
	    // handle the invalid form...
	  } else {
	  		$("#btnSubmit").button('loading');
	  }
	})
	
	//form validator config
	$("#grpTypeASI").click(function(){
		$("#grpTypeStdExpTotal").attr("data-validate","true");
		$("#grpType360Selector").attr("data-validate","false");
		$("#grpType360Chkbx").attr("data-validate","false");
		$("#grpTypeAsp360Chkbx").attr("data-validate","false");
		$(".requiredFor360").attr("data-validate","false");
		$(".requiredForAsp360").attr("data-validate","false");
		$(".panel-body-13EF").addClass('hidden')
		$(".panel-body-13AEF").addClass('hidden')
		$('#editForm').validator('update')

		$( ".groupCountStd" ).change(function() {
			var value = $( this ).val();
			if (value.indexOf('-') > -1)
			{$( this ).val("");}

			if (value.indexOf(0) > -1){$( this ).val("");}			

			var total = 0;
			$('input.groupCountStd').each(function() {
			    var num = parseInt(this.value, 10);
			    if (!isNaN(num)) {
			        total += num;
			    }
			});

			$("#grpTypeStdExpTotal").val(total);
		});
	});

	$("#grpType360").click(function(){
		$("#grpTypeStdExpTotal").attr("data-validate","false");
		$(".grpType360Selector").attr("data-validate","true");
		$('#editForm').validator('update');
	});

	$( ".grpType360Selector" ).change(function() {
		if ( $('#grpType360Chkbx').prop('checked')==true && $('#grpTypeAsp360Chkbx').prop('checked')==true){
			$(".requiredFor360").attr("data-validate","true");
			$(".requiredForAsp360").attr("data-validate","true");
			$("#grpType360Chkbx").attr("data-validate","true");
			$("#grpTypeAsp360Chkbx").attr("data-validate","true");
			$(".panel-body-13EF").removeClass('hidden')
			$(".panel-body-13AEF").removeClass('hidden')
			$('#editForm').validator('update');

			} else if ( $('#grpType360Chkbx').prop('checked')==true && $('#grpTypeAsp360Chkbx').prop('checked')==false )
				{
					$(".requiredFor360").attr("data-validate","true");
					$(".requiredForAsp360").attr("data-validate","false");
					$(".requiredForAsp360").val("");
					$("#grpType360Chkbx").attr("data-validate","true");
					$("#grpTypeAsp360Chkbx").attr("data-validate","false");
					$(".panel-body-13EF").removeClass('hidden')
					$(".panel-body-13AEF").addClass('hidden')
					$('#editForm').validator('update');

				} else if ( $('#grpType360Chkbx').prop('checked')==false && $('#grpTypeAsp360Chkbx').prop('checked')==true )
					{
						$(".requiredFor360").attr("data-validate","false");
						$(".requiredFor360").val("");
						$(".requiredForAsp360").attr("data-validate","true");
						$("#grpType360Chkbx").attr("data-validate","false");
						$("#grpTypeAsp360Chkbx").attr("data-validate","true");
						$(".panel-body-13EF").addClass('hidden')
						$(".panel-body-13AEF").removeClass('hidden')
						$('#editForm').validator('update');

					} else if ( $('#grpType360Chkbx').prop('checked')==false && $('#grpTypeAsp360Chkbx').prop('checked')==false){
						$("#grpType360Chkbx").attr("data-validate","true");
						$("#grpTypeAsp360Chkbx").attr("data-validate","true");
						$(".requiredFor360").val("");
						$(".requiredForAsp360").val("");
						$(".panel-body-13EF").addClass('hidden')
						$(".panel-body-13AEF").addClass('hidden')
						$('#editForm').validator('update');
						}
		$('#editForm').validator('update');
	});

	// prevent the user from putting in negative values in the expected field
	$(".groupCountStd").keypress(function(event) {
	  if ( event.which == 45 || event.which == 189 ) {
	      event.preventDefault();
	   }
	});

	$(".groupCount360").keypress(function(event) {
	  if ( event.which == 45 || event.which == 189 ) {
	      event.preventDefault();
	   }
	});

		//prevent user from entering negative numbers
	$( ".groupCount360" ).change(function() {
		var value = $( this ).val();
		if (value.indexOf('-') > -1)
		{
			$( this ).val("")
		}
		
		//prevent user from entering 0
		if (value.indexOf(0) > -1)
		{
			$( this ).val("")
		}		
	});
});

$(function () {

		var tomorrow = new Date();
		tomorrow.setDate(tomorrow.getDate() + 1);

		var dd = tomorrow.getDate();
		var mm = tomorrow.getMonth()+1; //January is 0!
		var yyyy = tomorrow.getFullYear();

		if(dd<10) {
		    dd = '0'+dd
		} 

		if(mm<10) {
		    mm = '0'+mm
		} 

		var tomorrowDate = mm + '/' + dd + '/' + yyyy;

	var today = new Date();
	$('#dp').datepicker({
		format: 'm/d/yyyy',
        numberOfMonths: 2,
		todayHighlight: true,
		todayBtn: true,
		showButtonPanel: true,
		startDate: tomorrowDate,
		autoclose: true
	})
});

</script>
</div>
</body>
</html>
<%
	set rsDB = nothing
%>