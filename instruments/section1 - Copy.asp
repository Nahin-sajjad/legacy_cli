<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

	Response.Buffer = true

	menuName = "inv"

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		Response.Redirect("inventory_iderr.asp")
	end if

	if not session("asiAllowed") and not session("oasiAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then Response.Redirect("login_inventory.asp?task=logout")

	dim dbug
	dbug = Request.QueryString("dbug") & ""

	personalPrivacy = Request.Form("personalPrivacy") ' 3/7/7
	if personalPrivacy = "" or isNull(personalPrivacy) then personalPrivacy = Request.querystring("pp")
	if lCase(personalPrivacy) = "true" then personalPrivacy = true
	if lCase(personalPrivacy) = "false" then personalPrivacy = false
	if personalPrivacy = "" or isNull(personalPrivacy) then Response.Redirect("consent_form_privacy.asp")

	'testing only
	if dbug="11" then 'jwdel
	'dbug=11
	response.write "<br><font color='red'><b>asiAllowed=" & session("asiAllowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>oasiAllowed=" & session("oasiAllowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>aspAsiAllowed=" & session("aspAsiAllowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>aspOasiAllowed=" & session("aspOasiAllowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>assetAllowed=" & session("assetAllowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>assetTaskAllowed=" & session("assetTaskAllowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>assetPosAllowed=" & session("assetPosAllowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>asi360Allowed=" & session("asi360Allowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>aspAsi360Allowed=" & session("aspAsi360Allowed") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>groupTypeID=" & session("groupTypeID") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>asi360Users=" & session("asi360Users") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>aspAsi360Users=" & session("aspAsi360Users") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>focalPerson=" & session("focalPerson") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>aspfocalPerson=" & session("aspfocalPerson") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>asplogin=" & session("asplogin") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>groupCode=" & session("groupCode") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>invFirstName=" & session("invFirstName") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>invLastName=" & session("invLastName") & "</b></font>" 'jwdel
	end if 'jwdel
	
	Response.ExpiresAbsolute = Now() - 1
	Response.Expires = 0
	Response.CacheControl = "no-cache"
  	
'	+++++	Define page vars
'	pageSingle = "ASI"
	tableWidth = 680
	colSpan = 3

	pageTitle = "Leadership Styles Test Section 1"
	
	select case session("lblVersion")
		case "13EM","13EF" '360
			iImage = "../images/lbl_360.gif"
		case "13AEM","13AEF" 'A-360
			iImage = "../images/lbl_A-ASI_360.png"
		case "13R" 'asi
			iImage = "../images/lbl_asi.gif"
		case "13O" 'oasi
			iImage = "../images/lbl_oasi.gif"
		case "13AR" 'A-asi
			iImage = "../images/lbl_A-ASI.png"
		case "13AO" 'A-oasi
			iImage = "../images/lbl_A-OASI.png"
		case else
			Response.Redirect("login_inventory.asp?task=logout")
	end select
	
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%

	session.Timeout =  60 ' 60 minutes to take the test
	session("lblStart") = Timer()

	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language")
	imgClose = ".gif' border='0'>"
	
	formSubmit = "images/button_section1.gif"
	formSubmitHover = "images/button_section1_hover.gif"
	
	textCount = 31
	dim section1()
	redim section1(textCount)
	if session("language") = "usa" then
		section1(1) = "The Assessment is split into three sections."
		section1(2) = "* The fields in blue are required to submit the Assessment."
		section1(3) = "Section 1<br>Personal Data"
		section1(4) = "&nbsp;First name:"
		section1(5) = "&nbsp;Last name:"
		section1(6) = "&nbsp;Email:"
		section1(7) = "&nbsp;Street address:"
		section1(8) = "&nbsp;Address (cont.):"
		section1(9) = "&nbsp;City:"
		section1(10) = "&nbsp;State:"
		section1(11) = "&nbsp;Zip/Postal Code:"
		section1(12) = "&nbsp;Country:"
		section1(13) = "&nbsp;Daytime Phone:"
		section1(14) = "<img src='images/button_section1.gif' border='0' alt='Submit section 1' width='131' height='28' name='submit_section1'>"
		section1(15) = "More information is required!"
		section1(16) = "Please enter at least one character for your first name."
		section1(17) = "Please enter at least two characters for your last name."
		section1(18) = "Personal<br>&nbsp;<br>Edition"
		section1(19) = "Please tell us if you are male or female."'	Megan Beyer ASI male/female project 2/18/04
		section1(20) = "I am the focal person’s current supervisor"
		section1(21) = "I am the focal person’s previous supervisor"
		section1(22) = "I am the focal person’s current peer"
		section1(23) = "I am the focal person’s direct report"
		section1(24) = "I am the focal person’s client"
		section1(25) = "Please select a country code"
		section1(26) = "Please enter at valid email address."
		section1(27) = "Please answer all of the Yes/No questions about your relationship with the focal person."
		section1(28) = "You have already completed this inventory.<br />Click <a href='login_inventory.asp?task=logout' class='linkMed'>HERE</a> to log out."
		section1(29) = "Focal person: "
		section1(30) = "Yes"
		section1(31) = "No"
	else
		for c = 1 to textCount
			section1(c) = imgOpen & "/section1_" & c & imgClose
		next
		
		section1(14) = imgOpen & "/section1_14.gif' border='0' name='submit_section1'>"
		section1(18) = imgOpen & "/info_group_6.gif'>"' use repeat image
		
		formSubmit = "images/" & session("language") & "/section1_14.gif"
		formSubmitHover = "images/" & session("language") & "/section1_14_hover.gif"

	end if ' session("language") = "usa"
	
	onLoad = "document.editForm.firstName.focus();"
	eCode = Request.QueryString("eCode")
	if eCode = "" then ' no error - first time to page - set defaults
	
	else ' error - retrieve entered fields

'			Validation error codes
		dim msgText(7) ' multiple message system : max of 9 codes allowed
		msgText(1) = section1(16) ' "Please enter at least one character for your first name."
		msgText(2) = section1(17) ' "Please enter at least two characters for your last name."
		msgText(3) = section1(26) ' "Please enter a valid email address."
		msgText(4) = section1(19) ' Megan Beyer ASI male/female project 2/18/04
		msgText(5) = section1(27) ' "Please answer all of the Yes/No questions about your relationship with the focal person."
		msgText(6) = section1(25) ' "Please select a country code."
		msgText(7) = section1(28) ' "You have already completed this inventory."

		select case (right(eCode,1))
			case 1
				onLoad = "document.editForm.firstName.focus();"
			case 2
				onLoad = "document.editForm.lastName.focus();"
			case 3
				onLoad = "document.editForm.email.focus();"
			case 4
				onLoad = "document.editForm.userSex.focus();"
			case 6
				onLoad = "document.editForm.country.value='';document.editForm.country.focus();"
		end select
	end if
		
	userSex = Request.QueryString("userSex")'	Megan Beyer ASI male/female project 2/18/04
	errorText = "<font color='#990000'>" & section1(15) & "</font><br>" & errorText

	'	check for use of the 'back' button
	session("saveUserSex")=userSex
	session("savePersonalPrivacy")=personalPrivacy
	session("fromSection1")=1
	if not invTmpInstrumentsTaken() then
		call saveTmpInstrumentsData() 'save the session variables
	else
		ecode=7 'already took inventory
		call saveTmpInstrumentsData() 'save the session variables
		Response.Redirect("confirm.asp")
	end if
'	if session("section1OK") then Response.Redirect("section1_process.asp?userSex=" & userSex & "&pp=" & personalPrivacy)
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};

	var button_section1 = new Image(); button_section1.src = "<%=formSubmit%>";
	var button_section1_hover = new Image(); button_section1_hover.src = "<%=formSubmitHover%>";

	function setDefaults() {
		var form = document.editForm;
		form.firstName.value = "Administrative";
		form.lastName.value = "User";
		}
		
	function send() {
		var ele=document.getElementById('divSubBtn');
		ele.style.display="none";
		document.body.style.cursor = 'wait';
		document.editForm.submit();  // Submit form
		}

		//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<!--<body background="../images/background.gif" onLoad="document.editForm.firstName.focus();">-->
<body onLoad=<%=onLoad%>>

<!--#include virtual='/ssi/banner.asp'-->

<!--<p align='center'>session("language")=<%=session("language")%></p>-->

<p align='center'><font class='fontLarge'><%=section1(1)%></font><br>
<font class='formFieldReq'><%=section1(2)%></font><br>&nbsp;<br>
<font class='fontHeading'><%=section1(3)%></font></p>
<%
'	Response.Write("session('adminAccess')-" & session("adminAccess") )
	if session("adminAccess") then Response.Write("<p align='center'><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:setDefaults();' class='linkMed'>Set default answers</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'></p>")

	if eCode <> "" then
		Response.Write("<p align='center' class='fontLarge'><font color='red'>" & msgText(right(eCode,1)) & "</font></p>")
	end if
%>
  <form method="post" action="section1_process.asp" name="editForm">
  <input type="hidden" name="version" value="1">
  <input type="hidden" name="personalPrivacy" value="<%=personalPrivacy%>">
	<%if validateEmail(session("invEmail")) then' was non not validate Email - email
	%>
	<input type="hidden" name="email" value="<%=session("invEmail")%>">
	<%end if%>

  <div align="center"><center>
  <table class='formField' cellspacing="0" cellpadding="0" width="680" border="0">
	<tr>
	  <td width="275"><img src="images/spacer.gif" width="200" height="1"></td>
	  <td width="200"><img src="images/spacer.gif" width="200" height="1"></td>
	  <td width="200"><img src="images/spacer.gif" width="200" height="1"></td>
	</tr>
	<tr>
	  <td height='26'><font class='formFieldReq'>*<%=section1(4)%>&nbsp;</font></td>
	  <td><input class='editFormTextFormat' name="firstName" size="25" value="<%=session("invFirstname")%>"></td>
	  <td align="center" rowspan="5" valign="middle" class='fontLarge'><%If session("groupCode") = "9999" then Response.Write("<font color='#000099'>" & section1(18) & "</font>")%></td>
    </tr>
	<tr>
	  <td height='26'><font class='formFieldReq'>*<%=section1(5)%>&nbsp;</font></td>
	  <td><input class='editFormTextFormat' name="lastName" size="25" value="<%=session("invLastname")%>"></td>
	</tr>
	<tr>
      <td height='26'><font class='formFieldReq'>*<%=section1(6)%>&nbsp;</font></td>
	<%if not validateEmail(session("invEmail")) then' email
	%>
      <td><input class='editFormTextFormat' name="email" size="25" value="<%=session("invEmail")%>"></td>
	<%else%>
      <td><input class='editFormTextFormat' name="emailx" size="25" value="<%=session("invEmail")%>" disabled></td>
	<%end if%>
	</tr>
    <tr>
      <td height='26'><%=section1(7)%>&nbsp;</td>
      <td><input class='editFormTextFormat' name="address" size="25" value="<%=session("invAddress")%>"></td>
    </tr>
    <tr>
      <td height='26'><%=section1(8)%>&nbsp;</td>
      <td><input class='editFormTextFormat' name="address2" size="25" value="<%=session("invAddress2")%>"></td>
    </tr>
    <tr>
      <td height='26'><%=section1(9)%>&nbsp;</td>
      <td><input class='editFormTextFormat' name="city" size="15" value="<%=session("invCity")%>"></td>
      <td align="center" rowspan="5" valign="bottom"><img src="<%=iImage%>" alt="The ASI Instrument" border="0" width="160" height="110"></td>
	</tr>
    <tr>
      <td height='26'><%=section1(10)%>&nbsp;</td>
      <td><input class='editFormTextFormat' name="state" size="15" value="<%=session("invState")%>"></td>
    </tr>
    <tr>
      <td height='26'><%=section1(11)%>&nbsp;</td>
      <td><input class='editFormTextFormat' name="zip" size="15" value="<%=session("invZip")%>"></td>
    </tr><!--
    <tr>
      <td height='26'><%=section1(12)%>&nbsp;</td>
      <td><input class='editFormTextFormat' name="country" size="15" value="<%=session("invCountry")%>"></td>
    </tr>-->
    <tr>
      <td height='26'><font class='formFieldReq'>*<%=section1(12)%>&nbsp;</font></td>
      <td><%call showCountries("country",session("invCountry"))%></td>
    </tr>
    <tr>
      <td height='26'><%=section1(13)%>&nbsp;</td>
      <td><input class='editFormTextFormat' name="phoneNum" size="15" value="<%=session("invPhone")%>"></td>
    </tr>
<%
    if (session("groupCode") = "9750" or session("groupCode") = "9751") and session("lblVersion") = "13R" then' Megan Beyer ASI male/female project 2/18/04
%>
		<tr>
		  <td height='26'><font class='formFieldReq'><i>Sex&nbsp;:</i></font></td>
		  <td class='formField'><input type="radio" name="userSex" value="1"<%if userSex="1" then Response.Write(" checked")%>>Male &nbsp;&nbsp;&nbsp;&nbsp; 
		  <input type="radio" name="userSex" value="2"<%if userSex="2" then Response.Write(" checked")%>>Female</td>
		</tr>
<%    
    end if
%>
	<%'if 360 and this is not the focal person but the evaluator, then ask these questsions
	'Yes = 2 and No = 1
	if session("groupTypeID") = 2 and session("focalPerson") <> 1 and session("aspfocalPerson") <> 1 then%>
		<tr><td colspan="2">&nbsp;</td></tr>
		<tr>
		  <td height='26'><%response.Write(section1(29))%>&nbsp;</td>
		  <td class='formField'><b><%=session("focalPersonName")%></b></td>
		</tr>
		<%for i=1 to 5%>
		<tr>
		  <td height='26'><font class='formFieldReq'><%=section1(i+19)%>&nbsp;</font></td>
		  <td class='formField'><input type="radio" name="relToFocalPerson<%=i%>" value="2"<%if session("relToFocalPerson" & i)="2" then%> checked<%end if%>><%=section1(30)%>
		  &nbsp;<input type="radio" name="relToFocalPerson<%=i%>" value="1"<%if session("relToFocalPerson" & i)="1" then%> checked<%end if%>><%=section1(31)%></td>
		</tr>
		<%next%>
	<%end if%>
  </table>
  </center></div>

<div id="divSubBtn" align="center"><center><!-- JavaScript submit and reset  -->
  <p><a href="JavaScript:send();" onMouseOver="submit_section1.src=button_section1_hover.src" onMouseOut="submit_section1.src=button_section1.src"><%=section1(14)%></a><br><noscript><br><input type='submit' value='Login' name='noJSsubmit'></noscript></p>
</center></div>

</form>

<hr align="center" style="width:680px;">
<!--<p align="center"><img src="images/pencil.gif" width="270" height="20"></p>-->
<img src='../images/spacer.gif' width='10' height='200'>
		
<script language="JavaScript">
<!--
	<%if session("groupTypeID") = 2 and (session("focalPerson")=1 or session("aspfocalPerson")=1) then%>
		if (document.editForm.firstName.value.length > 0) document.editForm.firstName.disabled=true;
		if (document.editForm.lastName.value.length > 0) document.editForm.lastName.disabled=true;
	<%end if%>
//-->
</script>

</body>
</html>
