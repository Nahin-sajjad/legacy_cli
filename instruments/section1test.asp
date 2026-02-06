<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

	Response.Buffer = true

	menuName = "inv"
	
	if not session("asiAllowed") and not session("oasiAllowed") then Response.Redirect("login_inventory.asp?task=logout")
	
	personalPrivacy = Request.Form("personalPrivacy") ' 3/7/7
	if personalPrivacy = "" or isNull(personalPrivacy) then personalPrivacy = Request.querystring("pp")
	if personalPrivacy = "" or isNull(personalPrivacy) then Response.Redirect("consent_form_privacytest.asp")
'	if lCase(personalPrivacy) = "true" then personalPrivacy = true
'	if lCase(personalPrivacy) = "false" then personalPrivacy = false
	
	Response.ExpiresAbsolute = Now() - 1
	Response.Expires = 0
	Response.CacheControl = "no-cache"
  	
'	+++++	Define page vars
'	pageSingle = "ASI"
	tableWidth = 680
	colSpan = 3

	pageTitle = "Leadership Styles Test Section 1"
	
	select case session("lblVersion")
		case "13EM","13EF"
			iImage = "../images/lbl_360.gif"
		case "13R"
			iImage = "../images/lbl_asi.gif"
		case "13O"
			iImage = "../images/lbl_oasi.gif"
		case else
			Response.Redirect("login_inventory.asp?task=logout")
	end select
	
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%

	session.Timeout =  60 ' 60 minutes to take the test
	session("lblStart") = Timer()

	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language")
	imgClose = ".gif' border='0'>"
	
	formSubmit = "images/button_section1.gif"
	formSubmitHover = "images/button_section1_hover.gif"
	
	textCount = 19
	dim section1()
	redim section1(textCount)
	if session("language") = "usa" then
		section1(1) = "The Inventory is split into three sections."
		section1(2) = "* The fields in blue are required to submit the Inventory."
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
		section1(17) = "Please enter more than two characters for your last name."
		section1(18) = "Personal<br>&nbsp;<br>Edition"
		section1(19) = "Please tell us if you are male or female."'	Megan Beyer ASI male/female project 2/18/04
		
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
			dim msgText(5) ' multiple message system : max of 9 codes allowed
			msgText(1) = section1(16) ' "Please enter at least one character for your first name."
			msgText(2) = section1(17) ' "Please enter more than two characters for your last name."
			msgText(3) = "Please enter a valid email address."
			msgText(4) = section1(19) ' Megan Beyer ASI male/female project 2/18/04
			
			select case (right(eCode,1))
				case 2
					onLoad = "document.editForm.lastName.focus();"
				case 3
					onLoad = "document.editForm.email.focus();"
				case 4
					onLoad = "document.editForm.sex.focus();"
			end select
	end if
		
	userSex = Request.QueryString("userSex")'	Megan Beyer ASI male/female project 2/18/04
	errorText = "<font color='#990000'>" & section1(15) & "</font><br>" & errorText
	
'	check for use of the 'back' button
	if session("section1OK") then Response.Redirect("section1_process.asp")
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--

	var button_section1 = new Image(); button_section1.src = "<%=formSubmit%>";
	var button_section1_hover = new Image(); button_section1_hover.src = "<%=formSubmitHover%>";

	function setDefaults() {
		var form = document.editForm;
		form.firstName.value = "Administrative";
		form.lastName.value = "User";
		}
		
	function send() {
		document.editForm.submit();  // Submit form
		}
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background="../images/background.gif" onLoad="document.editForm.firstName.focus();">

<!--#include virtual='/ssi/banner.asp'-->

<!--<p align='center'>session("language")=<%=session("language")%></p>-->

<p align='center'><font class='fontLarge'><%=section1(1)%></font><br>
<font class='formFieldReq'><%=section1(2)%></font><br>&nbsp;<br>
<font class='fontHeading'><%=section1(3)%></font></p>
<%
'	Response.Write("session('adminAccess')-" & session("adminAccess") )
	if session("adminAccess") then Response.Write("<p align='center'><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:setDefaults();' class='linkMed'>Set default answers</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'></p>")

	if eCode <> "" then
		Response.Write("<p align='center' class='fontLarge'>" & msgText(right(eCode,1)) & "</p>")
	end if
%>
  <form method="post" action="section1_processtest.asp" name="editForm">
  <input type="hidden" name="version" value="1">
  <input type="hidden" name="personalPrivacy" value="<%=personalPrivacy%>">

  <div align="center"><center>
  <table class='formField' cellspacing="0" cellpadding="0" width="680" border="0">
	<tr>
	  <td width="200"><img src="images/spacer.gif" width="200" height="1"></td>
	  <td width="200"><img src="images/spacer.gif" width="200" height="1"></td>
	  <td width="200"><img src="images/spacer.gif" width="200" height="1"></td>
	</tr>
	<tr>
	  <td height='26'><font class='formFieldReq'><%=section1(4)%>&nbsp;</font></td>
	  <td><input class='editFormTextFormat' name="firstName" size="25" value="<%=session("invFirstname")%>"></td>
	  <td align="center" rowspan="5" valign="middle" class='fontLarge'><%If session("groupCode") = "9999" then Response.Write("<font color='#000099'>" & section1(18) & "</font>")%></td>
    </tr>
	<tr>
	  <td height='26'><font class='formFieldReq'><%=section1(5)%>&nbsp;</font></td>
	  <td><input class='editFormTextFormat' name="lastName" size="25" value="<%=session("invLastname")%>"></td>
	</tr>
	<tr>
      <td height='26'><%=section1(6)%>&nbsp;</td>
      <td><input class='editFormTextFormat' name="email" size="25" value="<%=session("invEmail")%>"></td>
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
      <td height='26'><font class='formFieldReq'><%=section1(12)%>&nbsp;</font></td>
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
  </table>
  </center></div>

<div align="center"><center><!-- JavaScript submit and reset  -->
  <p><a href="JavaScript:send();" onMouseOver="submit_section1.src=button_section1_hover.src" onMouseOut="submit_section1.src=button_section1.src"><%=section1(14)%></a><br><noscript><br><input type='submit' value='Login' name='noJSsubmit'></noscript></p>
</center></div>

</form>

<p align="center"><img src="images/pencil.gif" width="270" height="20"></p>
<img src='../images/spacer.gif' width='10' height='200'>

</body>
</html>
