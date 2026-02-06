<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	translation required
'	english imaged required
	
	Response.Buffer = true

	menuName = "inv"
	
	if not session("asiAllowed") and not session("oasiAllowed") and not session("assetAllowed") then Response.Redirect("login_inventory.asp?task=logout")
	
'	+++++	Define page vars
	pageSingle = "L-BL Inventory"
	frameName = "consent_form_privacy"
	tableWidth = 680
	colSpan = 3

	pageTitle = "Group Leader / Participant Privacy Consent Form"
	
	inventoryURL = "section1test.asp" ' use form for ASI's and ASSETS's
	if session("lblVersion") = "13A" then inventoryURL = "../asset/asset_contact.asp"
	
	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language") & "/"
	imgClose = ".gif' border='0'>"
	
	textCount = 11
	dim consent()
	redim consent(textCount)
'	if session("language") = "usa" then
		consent(1) = "<font class='fontLarge'><b>" & pageTitle & "</b></font>"
		consent(2) = "If you are part of a pre-paid group you will be assigned to a group leader who may wish to view your personal contact information like your name, address, phone number and email address in order to reference the Inventory you submit."
		consent(3) = "You have the right to keep your personal contact information private from your group leader if that is your desire."
		
		consent(4) = "<b>Please select one of the options below then click the 'I confirm this privacy request' button.</b>"
		consent(5) = "Yes, I understand the above information and give permission for my group leader to view my personal contact information."
		consent(6) = "No, I do not give permission for my group leader to view my personal contact information."
	
		consent(7) = "<input type='button' name='accept2' class='submit' value='I confirm this privacy request' onClick='send();'>"
		consent(8) = "If you have any questions or would like additional information about research conducted by the Connective Leadership Institute <a href='../asi/contact_us.asp' class='linkMed'>please contact us</a>."
		consent(9) = "Please print this page for your own records so that you may have a copy of your " & pageTitle & "."
		consent(10) = "Click here for yes:"
		consent(11) = "Click here for no:"
'		else
'			for c = 1 to textCount
'				consent(c) = imgOpen & "/consent2_" & c & imgClose
'			next
			
'			consent(7) = "<a href='javascript:send();'>" & consent(7) & "</a>" ' add submit() link
'			consent(8) = "<a href='../asi/contact_us.asp' class='linkMed'>" & consent(8) & "</a>" ' add email link
		
'	end if ' session("language") = "usa"
			
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%> Leadership and management training</title>
<meta name="description" content="Connective Leadership Institute">
<meta name="keywords" content="Achieving Styles - achieving - connective leadership - connective - leadership - edge - jean - lipman - blumen - sociology - behaviors - job satisfaction - psycology - interdependent - connective era - organizational - ASI - OASI - ASSAI - inventory - instrument">

<link rel="stylesheet" href="../styles.css" type="text/css">

<script language="javascript">
<!--
	function send() {
		document.editForm.submit();
		}
//-->
</script>

</head>

<body background="../images/background.gif">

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
	<td align="left"><div align="center"><%=consent(1)%></div><br><%=consent(2)%><br>&nbsp;<br><%=consent(3)%><br>&nbsp;<br></td>
  </tr>
  <tr>
	<td colspan="3">
	<table class="fontMed" style="border: solid 1px #6699CC; background-color:#eeeeee;" border="0" cellpadding="4" cellspacing="0" width="100%">
	  <tr>
		<td align="left" colspan="2"><%=consent(4)%><br>&nbsp;</td>
	  </tr>
	  <tr>
		<td width="40" align='center'><img src="../images/system/icon_check.gif" WIDTH="18" HEIGHT="18"></td>
		<td><%=consent(5)%></td>
	  </tr>
	  <tr>
		<td></td>
		<td><%=consent(10)%>&nbsp;<input type="radio" name="personalPrivacy" value="false"></td>
	  </tr>
	  <tr>
		<td align="center" colspan="2">&nbsp;</td>
	  </tr>
	  <tr>
		<td align='center'><img src="../images/system/icon_ex.gif" WIDTH="18" HEIGHT="18"></td>
		<td><%=consent(6)%></td>
	  </tr>
		<td></td>
		<td><%=consent(11)%>&nbsp;<input type="radio" name="personalPrivacy" value="true">&nbsp;</td>
	  </tr>
	  <tr>
		<td align="center" colspan="2">&nbsp;</td>
	  </tr>
	  <tr>
		<td align="center" colspan="2"><%=consent(7)%></td>
	  </tr>
	</table>
	</td>
  <tr>
	<td align="left" colspan="3">&nbsp;<br><%=consent(8)%><br>&nbsp;<br><%=consent(9)%></td>
  </tr>

</table>
</center></div>

</form>

<p align="center"><img src="../images/div_curly.gif" width="40" height="19"></p>

<!--#include virtual='/ssi/footer.asp'-->

<p>&nbsp; </p>

</body>
</html>
