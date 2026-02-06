<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	translation required
'	english imaged required
	
	Response.Buffer = true
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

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

Function languageGetText(pageID,sectionCode,languageSelect)
	SQL1 = "SELECT * FROM foreign_text WHERE page_id = " & pageID & " AND section_code = '" & sectionCode & "' "
	set rsDB1 = Server.CreateObject("ADODB.Recordset")
	rsDB1.Open SQL1, languageConn, 0, 1
	Do While not rsDB1.EOF   'get language text
		languageGetText = rsDB1(languageSelect)
		if languageGetText = "" then 
			languageGetText = rsDB1("lang_usa")
		end if
		rsDB1.MoveNext
	Loop
	rsDB1.Close
End Function


	
'	+++++	Define page vars
	pageSingle = "L-BL Inventory"
	frameName = "consent_form_privacy"
	tableWidth = 680
	colSpan = 3

	pageTitle = "Group Leader / Participant Privacy Consent Form"
	
	inventoryURL = "section1_1.asp" ' use form for ASI's and ASSETS's
	if session("lblVersion") = "13A" or session("lblVersion") = "13TA" or session("lblVersion") = "13PA" then inventoryURL = "../asset/asset_contact.asp"
	
	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language") & "/"
	imgClose = ".gif' border='0'>"
	
	activeLanguage = "lang_" & session("language")
	textCount = 17
	dim privacy()
	redim privacy(textCount)
	privacy(1) = languageGetText(5, "privacy_01", activeLanguage)
	privacy(2) = languageGetText(5, "privacy_02", activeLanguage) & " "
	privacy(3) = languageGetText(5, "privacy_03", activeLanguage)
	
	privacy(4) = "<b>" & languageGetText(5, "privacy_04", activeLanguage) & "</b>"
'	privacy(5) = "Yes, I understand the above information and give permission for my Group Leader, " & session("groupleader") &", to view my results."

	privacy(7) = languageGetText(5, "privacy_07", activeLanguage)
	privacy(8) = languageGetText(5, "privacy_08", activeLanguage)
	privacy(9) = languageGetText(5, "privacy_09", activeLanguage)
'	privacy(10) = "Click here for yes:"
'	privacy(11) = "Click here for no:"
	privacy(12) = languageGetText(5, "privacy_12", activeLanguage)
	privacy(13) = languageGetText(5, "privacy_13", activeLanguage)
	privacy(14) = languageGetText(5, "privacy_14", activeLanguage)
	privacy(15) = languageGetText(5, "privacy_15", activeLanguage)
	privacy(16) = languageGetText(5, "privacy_16", activeLanguage)
	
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
	<td align="left"><div align="center"><font class='fontLarge'><b><%=privacy(1)%></b></font></div><br><%=privacy(2)%><% response.Write(session("groupleader")) %>.<br>&nbsp;<br><%=privacy(3)%><br>&nbsp;<br></td>
  </tr>
  <tr>
	<td colspan="3">
	<table class="fontMed" style="border: solid 1px #6699CC; background-color:#eeeeee;" border="0" cellpadding="4" cellspacing="0" width="100%">
	  <tr>
		<td align="left" colspan="2"><%=privacy(4)%><br>&nbsp;</td>
	  </tr>
	  <tr>
		<td width="40" align='right' valign='top'><input name="personalPrivacy" type="radio" value="false" checked></td>
		<td><%=privacy(13)%><br><%=privacy(14)%>&nbsp;<% response.Write(session("groupleader")) %>, <%=privacy(15)%></td>
	  </tr>
	  <tr>
		<td align="center" colspan="2">&nbsp;</td>
	  </tr>
	  <tr>
		<td align='right' valign='top'><input type="radio" name="personalPrivacy" value="true"></td>
		<td style="color:#777;"><%=privacy(16)%>, <% response.Write(session("groupleader")) %>, <%=privacy(15)%>.</td>
	  </tr>
		<td></td>
		<td><font class='fontSmall' style='color:#666666'><%=privacy(12)%></font></td>
	  </tr>
	  <tr>
		<td align="center" colspan="2">&nbsp;</td>
	  </tr>
	  <tr>
		<td align="center" colspan="2"><div id='divSubBtn'><input type='button' name='accept2' class='submit' value='<%=privacy(7)%>' onClick='send();'></div></td>
	  </tr>
	</table>
	</td>
  <tr>
	<td align="left" colspan="3">&nbsp;<br><a href='../asi/contact_us.asp' class='linkMed'><%=privacy(8)%></a><br>&nbsp;<br><%=privacy(9)%></td>
  </tr>

</table>
</center></div>

</form>

<p align="center"><img src="../images/div_curly.gif" width="40" height="19"></p>

<!--#include virtual='/ssi/footer.asp'-->

<p>&nbsp; </p>

</body>
</html>
