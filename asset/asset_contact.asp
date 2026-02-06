<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		Response.Redirect("inventory_iderr.asp")
	end if

	USver = true
	if session("language") <> "usa" then USver = false
	
	if not session("assetAllowed") and not session("assetTaskAllowed") and not session("assetPosAllowed") then Response.Redirect("../instruments/login_inventory.asp?task=logout")
	
	personalPrivacy = Request.Form("personalPrivacy") ' 3/7/7
	if personalPrivacy = "" or isNull(personalPrivacy) then personalPrivacy = Request.querystring("pp") & ""
	'if personalPrivacy = "" or isNull(personalPrivacy) then Response.Redirect("../instruments/consent_form_privacy.asp")
'	if lCase(personalPrivacy) = "true" then personalPrivacy = true
'	if lCase(personalPrivacy) = "false" then personalPrivacy = false
	
	Response.ExpiresAbsolute = Now() - 1
	Response.Expires = 0
	Response.CacheControl = "no-cache"
	
'	+++++	Define page vars
	pageSingle = "ASSET"
	frameName = "asset"
	tableWidth = 600
	colSpan = 3

	pageTitle = "L-BL ASSET Contact Information"
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	textCount = 15
	dim asset_section1()
	redim asset_section1(textCount)
	if session("language") = "usa" then
		asset_section1(1) = "The Assessment is split into six sections."
		asset_section1(2) = "* The fields in blue are required to submit the Assessment."
		asset_section1(3) = "First name: "
		asset_section1(4) = "Last name: "
		asset_section1(5) = "ASSET Description: "
		asset_section1(6) = "Email: "
		asset_section1(7) = "Street address: "
		asset_section1(8) = "Address (cont.): "
		asset_section1(9) = "City: "
		asset_section1(10) = "State: "
		asset_section1(11) = "Zip/Postal Code: "
		asset_section1(12) = "Country: "
		asset_section1(13) = "Daytime Phone: "
		asset_section1(14) = "Submit Section 1: "
		asset_section1(15) = "Section 1:<br>Personal Data"
	else
		for c = 1 to textCount
			asset_section1(c) = imgOpen & "/asset_section1_" & c & imgClose
		next
		
		

	end if ' session("language") = "usa"


	session.Timeout = 90 ' 90 minutes to take the test
	session("lblStart") = Timer()
	
			dim msgText(6) ' multiple message system : max of 9 codes allowed
			msgText(1) = "Please enter at least one character for your first name."
			msgText(2) = "Please enter more than two characters for your last name."
			msgText(3) = "Please enter a valid email address."
			msgText(4) = "Please enter a descriptive title for this ASSET."
			msgText(5) = "You have already completed this inventory.<br />Click <a href='../instruments/login_inventory.asp?task=logout' class='linkMed'>HERE</a> to log out."
			msgText(6) = "Please select a country code."
	onLoad = "document.editForm.firstName.focus();"
	eCode = Request.QueryString("eCode")
	if eCode = "" then ' no error - first time to page - set defaults
		'session("invTitle") = ""
		
		if session("adminAccess") then
			session("invFirstName") = "Administrative"
			session("invLastName") = "User"
			session("invTitle") = "Test ASSET"
		end if
		
		else ' error - retrieve entered fields

'			Validation error codes
			
			select case (right(eCode,1))
				case 1
					onLoad = "document.editForm.firstName.focus();"
				case 2
					onLoad = "document.editForm.lastName.focus();"
				case 3
					onLoad = "document.editForm.email.focus();"
				case 4
					onLoad = "document.editForm.assetTitle.focus();"
			end select
	end if

	'check if already processed sections 1-6 -- back button check
	dim newbool
	newbool = invTmpAssetsTaken() 'check if finished taking asset
	newbool = mid(newpid,1,1)
	if newbool = "1" then
		'already processed sections 1-6
		call saveTmpInstrumentsData() 'save the session variables
		Response.Redirect("asset_confirm.asp?pp=" & personalPrivacy)
	else
		'did not process all sections 1-6
		dim urlSect
		urlSect = invTmpAssetsSect() 'get current asset inventory section
		if urlSect = 6 then
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect("asset_confirm.asp?pp=" & personalPrivacy)
		elseif urlSect > 0 and urlSect+1 <> section then
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect("asset_content.asp?section=" & urlSect+1 & "&pp=" & personalPrivacy & "&rd=1")
		end if
	end if
	call saveTmpInstrumentsData() 'save the session variables
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<%
%>
<form name="myform">
<input type="hidden" value="<%response.Write(msgText(1))%>" name="msgText1">
<input type="hidden" value="<%response.Write(msgText(2))%>" name="msgText2">
<input type="hidden" value="<%response.Write(msgText(3))%>" name="msgText3">
<input type="hidden" value="<%response.Write(msgText(4))%>" name="msgText4">
<input type="hidden" value="<%response.Write(msgText(5))%>" name="msgText5">
<input type="hidden" value="<%response.Write(msgText(6))%>" name="msgText6">
</form>
<script language="JavaScript">
<!--
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};

	function send() {
		var ele=document.getElementById('divSubBtn');
		if (ele) { ele.style.display="none"; }
		if (validate()) {
			document.editForm.submit();  // Submit form
		} else {
			if (ele) { ele.style.display=""; }
		}
	}
	
	function validate() {
		var form = document.editForm;
		if (form.firstName.value.length < 1) {
			alert(document.myform.elements['msgText1'].value);
			form.firstName.focus();
			return (false);
			}

		if (form.lastName.value.length < 2) {
			alert(document.myform.elements['msgText2'].value);
			form.lastName.focus();
			return (false);
			}
			
		if (form.assetTitle.value.length < 2) {
			alert(document.myform.elements['msgText4'].value);
			form.assetTitle.focus();
			return (false);
			}
			
		return (true); // validation ok
		}
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatLong { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 400px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" background="../images/background.gif" topmargin="0" leftmargin="0">

<!--#include virtual='/ssi/banner.asp'-->

<%	if USver then
		assetType="ASSET"
		if session("assetTaskAllowed") then assetType="ASSET-T"
		if session("assetPosAllowed") then assetType="ASSET-P"
		Response.Write("<p align='center' class='fontLarge'>"& asset_section1(1) & chr(10))
		Response.Write("<p align='center' class='fontLarge'>"& asset_section1(15) & chr(10))
		Response.Write("<br><font class='formFieldReq'><font size='1'>"& asset_section1(2) &"</font></font></p>" & chr(10))
		else
			Response.Write("<div align='center'><img src='images/language/" & session("language") & "_s1_heading.gif' width='600' height='140'></div>" & chr(10))
	end if ' USver

'	if errorNum <> "" then
'		Response.Write("<p align='center' class='fontLarge'><font color='#cc0000'>Data required!</font><br>" & errorText & "</p>")
'	end if
%>
  <form method="post" action="asset_contact_process.asp" name="editForm">
  <input type="hidden" name="personalPrivacy" value="<%=personalPrivacy%>">
<%if not notValid(session("invEmail"),6) then%>
	<input type="hidden" name="email" value="<%=session("invEmail")%>">
<%end if%>

  <div align="center"><center>
  <table class='formField' cellspacing="0" cellpadding="0" width="600" border="0">
	<tr>
	  <td width="200"><img src="../images/spacer.gif" width="200" height="1"></td>
	  <td width="200"><img src="../images/spacer.gif" width="200" height="1"></td>
	  <td width="200"><img src="../images/spacer.gif" width="200" height="1"></td>
	</tr>
<%
	if eCode="5" then
		call displayValidationMsgNoErrors(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
	else
		call displayValidationMsg(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
	end if
%>
	<tr>
	  <td height='26'><%
			if USver then
				Response.Write("&nbsp;<font class='formFieldReq'>"& asset_section1(3) &"&nbsp;</font>")
				else
					Response.Write("<img src='images/language/" & session("language") & "_s1_firstName.gif' width='200' height='26'>")
			end if %>
	  </td>
	  <td><input class='editFormTextFormat' name="firstName" size="20" value="<%=session("invFirstname")%>"></td>
	  <td align="center" rowspan="2" valign="middle"><%If session("groupCode") = "9999" and USver then Response.Write("<font color='#0000ff' size='6'>Personal<br>Edition</font>")%></td>
    </tr>
	<tr>
	  <td height='26'><%
			if USver then
				Response.Write("&nbsp;<font class='formFieldReq'>"& asset_section1(4) &"</font>")
				else
					Response.Write("<img src='images/language/" & session("language") & "_s1_lastName.gif' width='200' height='26'>")
			end if %>
	  <td><input class='editFormTextFormat' name="lastName" size="20" value="<%=session("invLastname")%>"></td>
	</tr>
	<tr>
	  <td height='26'><%
			if USver then
				Response.Write("&nbsp;<font class='formFieldReq'>"& asset_section1(5) &"</font>")
				else
					Response.Write("<img src='images/language/" & session("language") & "_s1_assetTitle.gif' width='200' height='26'>")
			end if %>
	  <td colspan='<%=colSpan-1%>'><input class='editFormTextFormatLong' name="assetTitle" size="20" maxlength='50' value="<%=session("invTitle")%>"></td>
	</tr>
	<tr>
      <td height='26'><%
			if USver then
				Response.Write("&nbsp;<font class='formFieldReq'>"& asset_section1(6) &"</font>")
				else
					Response.Write("<img src='images/language/" & session("language") & "_s1_email.gif' width='200' height='26'>")
			end if %>
	<%if notValid(session("invEmail"),6) then%>
      <td colspan='<%=colSpan-1%>'><input class='editFormTextFormat' name="email" size="20" value="<%=session("invEmail")%>"></td>
	<%else%>
      <td colspan='<%=colSpan-1%>'><input class='editFormTextFormat' name="emailx" size="20" value="<%=session("invEmail")%>" disabled></td>
	<%end if%>
	</tr>
    <tr>
      <td height='26'><%
			if USver then
				Response.Write(asset_section1(7))
				else
					Response.Write("<img src='images/language/" & session("language") & "_s1_add.gif' width='200' height='26'>")
			end if %></td>
      <td colspan='<%=colSpan-1%>'><input class='editFormTextFormat' name="address" size="20" value="<%=session("invAddress")%>"></td>
    </tr>
    <tr>
      <td height='26'><%
			if USver then
				Response.Write(asset_section1(8))
				else
					Response.Write("<img src='images/language/" & session("language") & "_s1_add2.gif' width='200' height='26'>")
			end if %>
      <td colspan='<%=colSpan-1%>'><input class='editFormTextFormat' name="address2" size="20" value="<%=session("invAddress2")%>"></td>
    </tr>
    <tr>
      <td height='26'><%
			if USver then
				Response.Write(asset_section1(9))
				else
					Response.Write("<img src='images/language/" & session("language") & "_s1_city.gif' width='200' height='26'>")
			end if %>
      <td><input class='editFormTextFormat' name="city" size="20" value="<%=session("invCity")%>"></td>
      <td align="center" rowspan="5" valign="middle"><img src="../images/lbl_asset.gif" alt="The ASI Instrument" border="0" width="160" height="110"></td>
	</tr>
    <tr>
      <td height='26'><%
			if USver then
				Response.Write(asset_section1(10))
				else
					Response.Write("<img src='images/language/" & session("language") & "_s1_state.gif' width='200' height='26'>")
			end if %>
      <td><input class='editFormTextFormat' name="state" size="20" value="<%=session("invState")%>"></td>
      </tr>
    <tr>
      <td height='26'><%
			if USver then
				Response.Write(asset_section1(11))
				else
					Response.Write("<img src='images/language/" & session("language") & "_s1_zip.gif' width='200' height='26'>")
			end if %>
      <td><input class='editFormTextFormat' name="zip" size="20" value="<%=session("invZip")%>"></td>
    </tr>
    <tr>
      <td height='26'><%
			if USver then
				Response.Write(asset_section1(12))
				else
					Response.Write("<img src='images/language/" & session("language") & "_s1_country.gif' width='200' height='26'>")
			end if %>
      <td><%call showCountries("country",session("invCountry"))%></td>
    </tr>
    <tr>
      <td height='26'><%
			if USver then
				Response.Write(asset_section1(13))
				else
					Response.Write("<img src='images/language/" & session("language") & "_s1_phone.gif' width='200' height='26'>")
			end if %>
      <td><input class='editFormTextFormat' name="phoneNum" size="20" value="<%=session("invPhone")%>"></td>
    </tr>
    
  </table>
  </center></div>

<div id='divSubBtn' align="center"><center>
  <p><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="JavaScript:send();" class="linkMed">Continue</a>&nbsp;<img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18"></p>
<p style="color:#999;">Language set: 
<%
response.Write(session("language"))
%>
</p>  
</center></div>

</form>


<img src='../images/spacer.gif' width='10' height='400'>

</body>
</html>
