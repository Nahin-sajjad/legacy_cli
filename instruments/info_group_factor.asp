<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	version 8.0 5/14/2004
'	1/16/2002

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
		call restoreTmpInstrumentsData() 'restore session variables
	end if

	menuName = "inv"

	if session("groupCode") = "" or isNull(session("groupCode")) then Response.Redirect("login_inventory.asp?task=logout")

	if session("groupCode") = "9999" or session("groupCode") = 0 then
		session("language") = ""
		session("lblVersion") = ""
		session("groupCode") = 0
		session("passAccess") = false
		session("resultsAccess") = false
		
		session("groupName") = ""
		session("adminAccess") = false
		session("asiAllowed") = false
		session("oasiAllowed") = false
		session("assetAllowed") = false
		session("assetTaskAllowed") = false
		session("assetPosAllowed") = false
		Response.Redirect("info.asp) ' do not allow 9999 at this time
	end if

	if not session("asiAllowed") and not session("oasiAllowed") then Response.Redirect("login_inventory.asp?task=logout")

%>
<html>

<head>
<title>ASI - Use an inventory as part of a group</title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner.asp'-->

<form method="post" action="instrument.asp?lblVersion=13R" name="x">

<div align="center"><center>
<table class='tableStyle2m' border="0" width="680" cellspacing="0" cellpadding="2">
  <tr>
	<td><img height="1" src="images/spacer.gif" width="300"></td>
	<td><img height="1" src="images/spacer.gif" width="300"></td>
  </tr>
  <tr>
    <td valign="center" colspan="2" class="fontMed"><font face="Bookman Old Style,Arial" size="4"><img align="left" border="0" height="100" hspace="16" src="../images/logo_inventories.gif" width="100" valign="top">&nbsp;<br>You are logged in as part of the <br>ASI Instrumental factor analysis group 9001.<br>&nbsp;</font></td>
  </tr>
  <tr>
    <td colspan="2" align="middle" class="fontMed"><font face="Bookman Old Style,Arial" size="3">&nbsp;<br><b>INFORMED CONSENT FORM AGREEMENT<br>TO PARTICIPATE IN RESEARCH</b><br>&nbsp;</font></td>
  </tr>
  <tr>
    <td colspan="2" align="left" class="fontMed"><font face="Bookman Old Style,Arial" size="3"><b>Title of Research:</b> The development and validation of the revised Achieving Styles Inventory Instrumental Scales<br>&nbsp;</font></td>
  </tr>
  <tr>
    <td class="fontMed"><b>Researchers:</b><br>Jean Lipman-Blumen, Ph.D.<br>Erin S. Kappenberg, M.A.</font></td>
    <td class="fontMed">&nbsp;<br>(909) 621-8083<br>(714) 272-2310</font></td>
  </tr>
  <tr>
    <td colspan="2" align="left"><font face="Bookman Old Style,Arial" size="3">&nbsp;<br><b>Purpose:</b><br>&nbsp;&nbsp;&nbsp;&nbsp;The purpose of this project is to revise several scales of the Achieving Styles Inventory. If you agree to be a part of this project, you will be asked for your name (contact information is optional) and to complete two questionnaires that will take approximately 15 minutes. Your participation is voluntary and you may withdraw from the study at any time without consequence.<br>
    &nbsp;<br>&nbsp;&nbsp;&nbsp;&nbsp;You are encouraged to 
      respond to the questionnaire items as <u>honestly</u> as possible. Please 
      do not over think your responses. Just write down your <u>first response</u> to the items.<br>
    &nbsp;<br>&nbsp;&nbsp;&nbsp;&nbsp;The information you provide will help us develop a standardized instrument that measures how individuals achieve their goals. By developing a standardized measure of achievement, individuals can identify their current achieving style and possibly expand how they achieve their goals by developing the Achieving Styles they use less frequently.<br>
    &nbsp;<br>&nbsp;&nbsp;&nbsp;&nbsp;There are no known risks in 
      participating in this project. All the information you provide will be 
      kept confidential. Your name will not be associated with any of the 
      information you provide to ensure your anonymity. If you experience 
      concerns as a result of participating in this project, you may immediately 
      stop your participation with no penalty or consequence. Please remember to 
      print a copy of this consent form for your records.<br>&nbsp;</font>                                                                       </td>
  </tr>
  <tr>
    <td colspan="2" align="middle"><font face="Bookman Old Style,Arial" size="3"><b>By clicking on the &quot;accept&quot; button, I verify that I have read and understand the above information and that I consent to participate in this project.</b><br>&nbsp;</font></td>
  </tr>
  <tr>
    <td colspan="2" align="middle"><input type='submit' class='submit' value="Accept" name="submit"></td>
  </tr>
</table>
</center></div>

<hr width="500" size="3">

<p align="center">Do you need help?<br>Directions for <a href="usingtheASI.asp">using 
the ASI</a> as part of a pre-paid group.<br>The <a href="faq_asi.asp">FAQ</a> page lists common questions and their solutions.</p>
</font>

</form>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>
