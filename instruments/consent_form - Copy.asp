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
				response.redirect("../asset/asset_contact.asp")
			else
				call saveTmpInstrumentsData() 'save the session variables
				response.redirect("section1_process.asp")
			end if
		end if
	end if
	
	if not session("asiAllowed") and not session("oasiAllowed") and not session("assetAllowed") and not session("assetTaskAllowed") and not session("assetPosAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then response.redirect("login_inventory.asp?task=logout")
	
'	+++++	Define page vars
	pageSingle = "L-BL Inventory"
	frameName = "consent_form"
	tableWidth = 680
	colSpan = 3

	pageTitle = "Consent Form"
	
	inventoryURL = "consent_form_privacy.asp" ' next page to go to
	
	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language") & "/"
	imgClose = ".gif' border='0'>"
	
	textCount = 9
	dim consent()
	redim consent(textCount)
	if session("language") = "usa" then
		consent(1) = "<font class='fontLarge'><b>" & pageTitle & "</b></font>"'<br><img src='images/spacer.gif' width='10' height='4'><br><input type='button' name='accept1' value='I consent' onClick='send();document.consentForm.submit();'>"
		consent(2) = "By completing an Assessment on the Connective Leadership Institute website, you are contributing to the accumulating database used by the Connective Leadership Institute to conduct research. The research undertaken by the Institute focuses on Achieving Styles and their relationship to numerous other individual and organizational concepts."
		consent(3) = "There are no foreseeable risks associated with the Assessments. We do, however, expect that the detailed analysis of your results and your Connective Leadership/Achieving Styles Profile, based on the Achieving Styles Model, will benefit you by providing new information about how you go about accomplishing your tasks and leading others."
		consent(4) = "Please understand that participation is completely voluntary. Your decision to complete the Assessment(s) in no way will affect your current or future relationship with the Connective Leadership Institute. You have the right to withdraw from the research at any time without penalty."
		consent(5) = "Your individual privacy will be maintained in all publications or presentations resulting from our research. In the demographic section of the Assessments, you are required to fill in the first and last name boxes in order for you to access your data at a later time. In order to preserve the confidentiality of your responses, only those staff people with administrative status at the Connective Leadership Institute will have access to the records in the Achieving Styles Database."
		consent(6) = "<b>By clicking the button below, I confirm that I understand the above information and give permission for my Assessment to be entered into the Achieving Styles Database and potentially be used for research purposes.</b>"
		consent(7) = "<input type='button' name='accept2' class='submit' value='I voluntarily consent to participate in this research' onClick='send();document.consentForm.submit();'>"
		consent(8) = "If you have any questions or would like additional information about research conducted by the Connective Leadership Institute <a href='../asi/contact_us.asp' class='linkMed'>please contact us</a>."
		consent(9) = "Please print this page for your own records so that you may have a copy of your Consent Form."

		else
			for c = 1 to textCount
				consent(c) = imgOpen & "consent_" & c & imgClose
			next
			
			consent(7) = "<a href='javascript:document.consentForm.submit();'>" & consent(7) & "</a>" ' add submit() link
			consent(8) = "<a href='../asi/contact_us.asp' class='linkMed'>" & consent(8) & "</a>" ' add email link
		
	end if ' session("language") = "usa"
	call saveTmpInstrumentsData() 'save the session variables
			
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%> Leadership and management training</title>
<meta name="description" content="Connective Leadership Institute - Prof. Jean Lipman-Blumen - The Connective Edge">
<meta name="keywords" content="Achieving Styles - achieving - connective leadership - connective - leadership - edge - jean - lipman - blumen - sociology - behaviors - job satisfaction - psycology - interdependent - connective era - organizational - ASI - OASI - ASSAI - inventory - instrument">

<link rel="stylesheet" href="../styles.css" type="text/css">
<script language='javascript'>
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};

	function send() {
		var ele=document.getElementById('divSubBtn');
		if (ele) { ele.style.display="none"; }
		ele=document.getElementById('divSubBtn2');
		if (ele) { ele.style.display="none"; }
		document.body.style.cursor = 'wait';
		return true;
	}
	
	function resetCursorSubmit() {
		var ele=document.getElementById('divSubBtn');
		if (ele) { ele.style.display=""; }
		document.body.style.cursor = 'default';
	}
</script>
</head>

<body onload='resetCursorSubmit();'>

<!--#include virtual='/ssi/banner.asp'-->

<form method='post' action='<%=inventoryURL%>' name='consentForm' onsubmit='return send();'>

<div align="center"><center>
<table class='tableStyle2m' border="0" cellpadding="2" cellspacing="0" width="680">
  <tr>
	<td align="left" colspan="3"><div id='divSubBtn' align='center'><%=consent(1)%></div><br><img src="../images/logo_inventories.gif" width="100" height="100" border='0' style="float:left; margin-right:5px;"><%=consent(2)%><br>&nbsp;<br><%=consent(3)%><br>&nbsp;<br></td>
  </tr>
  <tr>
	<td colspan="3"><%=consent(4)%><br>&nbsp;<br><%=consent(5)%><br>&nbsp;</td>
  </tr>
  <tr>
	<td colspan="3">
	<table class='fontMed' style='border: solid 1px #6699CC; background-color:#eeeeee;' border="0" cellpadding="4" cellspacing="0" width="100%">
	  <tr>
		<td align='left'><%=consent(6)%><br>&nbsp;</td>
	  </tr>
	  <tr>
		<td align='center'><div id='divSubBtn2'><%=consent(7)%></div></td>
	  </tr>
	</table>
	</td>
  <tr>
	<td align='left' colspan='3'>&nbsp;<br><%=consent(8)%><br>&nbsp;<br><%=consent(9)%></td>
  </tr>

</table>
</center></div>

</form>

<p align="center"><img src="../images/div_curly.gif" width="40" height="19"></p>

<!--#include virtual='/ssi/footer.asp'-->

<p>&nbsp; </p>

</body>
</html>
