<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	translation required
'	english imaged required
	
	Response.Buffer = true

	menuName = "inv"

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	end if

	if p_uid = "" then
		'do nothing
	else
		dim S1OK
		S1OK = invTmpChkSection1() 'check if section 1 one
		if S1OK = "1" then
			if session("lblVersion") = "13A" or session("lblVersion") = "13TA" or session("lblVersion") = "13PA" then
				call saveTmpInstrumentsData() 'save the session variables
				Response.Redirect("../asset/asset_contact.asp")
			else
				call saveTmpInstrumentsData() 'save the session variables
				Response.Redirect("section1_process.asp")
			end if
		end if
	end if

	if not session("asiAllowed") and not session("oasiAllowed") and not session("assetAllowed") and not session("assetTaskAllowed") and not session("assetPosAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then Response.Redirect("login_inventory.asp?task=logout")
	
'	+++++	Define page vars
	pageSingle = "L-BL Inventory"
	frameName = "consent_form_privacy"
	tableWidth = 680
	colSpan = 3

	pageTitle = "Group Leader / Participant Privacy Consent Form"
	
	inventoryURL = "section1.asp" ' use form for ASI's and ASSETS's
	if session("lblVersion") = "13A" or session("lblVersion") = "13TA" or session("lblVersion") = "13PA" then inventoryURL = "../asset/asset_contact.asp"
	
	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language") & "/"
	imgClose = ".gif' border='0'>"
	
	textCount = 17
	dim consent()
	redim consent(textCount)
'	if session("language") = "usa" then
		consent(1) = pageTitle
		consent(2) = "As a part of this group, you have been assigned to a Group Leader who may wish to view your results. Your group leader is "
		consent(3) = "By default, the Group Leader is given the permission to view your results.  Nevertheless, the Connective Leadership Institute (CLI) protects the right of all users to keep their results private from their Group Leader, if desired."
		
		consent(4) = "<b>Please select one of the options below.  Then, click the 'I confirm this Privacy Request' button.</b>"
		consent(5) = "Yes, I understand the above information and give permission for my Group Leader, " & session("groupleader") &", to view my results."
		consent(6) = "<span style='color:#666666'>No, I do not give permission for my Group Leader, " & session("groupleader") &", to view my results.*</span>"
	
		consent(7) = "I Confirm This Privacy Request"
		consent(8) = "If you have any questions or would like additional information about research conducted by the Connective Leadership Institute, please contact us."
		consent(9) = "Please print this page for your own records so that you may have a copy of your " & pageTitle & "."
		consent(10) = "Click here for yes:"
		consent(11) = "Click here for no:"
		consent(12) = "*Please be aware that by selecting this option you may not have access to your individual results until after your Group closure date (please see the ""Participant Instructions"" email that your Group Leader forwarded to you).  In order to retrieve your results after the closure date, please contact the Connective Leadership Institute (by phone or email) with your request.  Please allow 2-3 business days to process your request."
		consent(13) = "[Recommended]"
		consent(14) = "Yes, I understand the above information and give my permission for my Group Leader, "
		consent(15) = ", to view my results."
		consent(16) = "No, I do not give permission for my Group Leader, "
		consent(17) = "."
		
'	else
'		for c = 1 to textCount
'			consent(c) = imgOpen & "consent2_" & c & imgClose
'		next
		
'		consent(7) = "<a href='javascript:send();'>" & consent(7) & "</a>" ' add submit() link
'		consent(8) = "<a href='../asi/contact_us.asp' class='linkMed'>" & consent(8) & "</a>" ' add email link
		
'	end if ' session("language") = "usa"
		call saveTmpInstrumentsData() 'save the session variables
			
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%> Leadership and management training</title>
<meta name="description" content="Connective Leadership Institute">
<meta name="keywords" content="Achieving Styles - achieving - connective leadership - connective - leadership - edge - jean - lipman - blumen - sociology - behaviors - job satisfaction - psychology - interdependent - connective era - organizational - ASI - OASI - ASSAI - inventory - instrument">

<link rel="stylesheet" href="../styles.css" type="text/css">

<script language="javascript">
<!--
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};

	function send() {
		var ele=document.getElementById('divSubBtn');
		ele.style.display="none";
		document.body.style.cursor = 'wait';
		document.editForm.submit();
		}
	
	function resetCursorSubmit() {
		var ele=document.getElementById('divSubBtn');
		if (ele) { ele.style.display=""; }
		document.body.style.cursor = 'default';
	}
//-->
</script>

</head>

<body onload='resetCursorSubmit();'>

<!--#include virtual='/ssi/banner.asp'-->

<form method="post" action="<%=inventoryURL%>" name="editForm">

<div align="center"><center>
<table class="tableStyle2m" border="0" cellpadding="2" cellspacing="0" width="680">
  <tr>
	<td><img src="images/spacer.gif" height="1" width="50"></td>
	<td><img src="images/spacer.gif" height="1" width="50"></td>
	<td><img src="images/spacer.gif" height="1" width="500"></td>
  </tr>
  <tr>
	<td align="center" class="fontSmall" colspan="2" valign="top"><img src="images/spacer.gif" width="10" height="40"><br><img src="../images/logo_inventories.gif" width="100" height="100" border="0"></td>
	<td align="left"><div align="center"><font class='fontLarge'><b><%=consent(1)%></b></font></div><br><%=consent(2)%><% response.Write(session("groupleader")) %><%=consent(17)%><br>&nbsp;<br><%=consent(3)%><br>&nbsp;<br></td>
  </tr>
  <tr>
	<td colspan="3">
	<table class="fontMed" style="border: solid 1px #6699CC; background-color:#eeeeee;" border="0" cellpadding="4" cellspacing="0" width="100%">
	  <tr>
		<td align="left" colspan="2"><%=consent(4)%><br>&nbsp;</td>
	  </tr>
	  <tr>
		<td width="40" align='right' valign='top'><input name="personalPrivacy" type="radio" value="false" checked></td>
		<td><%=consent(13)%><br><%=consent(14)%><% response.Write(session("groupleader")) %><%=consent(15)%></td>
	  </tr>
	  <tr>
		<td align="center" colspan="2">&nbsp;</td>
	  </tr>
	  <tr>
		<td align='right' valign='top'><input type="radio" name="personalPrivacy" value="true"></td>
		<td><%=consent(16)%><% response.Write(session("groupleader")) %><%=consent(15)%></td>
	  </tr>
		<td></td>
		<td><font class='fontSmall' style='color:#666666'><%=consent(12)%></font></td>
	  </tr>
	  <tr>
		<td align="center" colspan="2">&nbsp;</td>
	  </tr>
	  <tr>
		<td align="center" colspan="2"><div id='divSubBtn'><input type='button' name='accept2' class='submit' value='<%=consent(7)%>' onClick='send();'></div></td>
	  </tr>
	</table>
	</td>
  <tr>
	<td align="left" colspan="3">&nbsp;<br><a href='../asi/contact_us.asp' class='linkMed'><%=consent(8)%></a><br>&nbsp;<br><%=consent(9)%></td>
  </tr>

</table>
</center></div>

</form>

<p align="center"><img src="../images/div_curly.gif" width="40" height="19"></p>

<!--#include virtual='/ssi/footer.asp'-->

<p>&nbsp; </p>

</body>
</html>
