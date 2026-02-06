<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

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
		Response.Redirect("info.asp") ' do not allow 9999 at this time
	end if

	if not session("asiAllowed") and not session("oasiAllowed") and not session("assetAllowed") then Response.Redirect("login_inventory.asp?task=logout")

	if session("groupCode") = 9001 then Response.Redirect("info_group_factor.asp")' factor analysis project 12/12/01

'	+++++	Define page vars
	tableWidth = 600
	colSpan = 0
	if session("asiAllowed") then colSpan = colSpan + 1
	if session("oasiAllowed") then colSpan = colSpan + 1
	if session("assetAllowed") then colSpan = colSpan + 1
		
	pageTitle = "Use an Inventory as part of a group:"
	
	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language")
	imgClose = ".gif' border='0'>"
	
	
	textCount = 8
	dim info_group()
	redim info_group(textCount)
	if session("language") = "usa" then
		info_group(1) = "You are logged in as part of<br>" & session("groupName") & "'s group (" & session("groupCode") & ")."
		info_group(2) = "Choose the Inventory you would like to use:"
		info_group(3) = "Take the L-BL ASI"
		info_group(4) = "Take the L-BL OASI"
		info_group(5) = "Take the L-BL ASSET"
		info_group(6) = "Personal Edition"
		info_group(7) = "Do you need help?<br>Directions for <a href='usingtheASI.asp' class='linkMed'>using the Inventories</a> as part of a pre-paid group.<br>The <a href='faq_asi.asp' class='linkMed'>FAQ</a> page lists common questions and their solutions."

		else
			for c = 1 to textCount
				info_group(c) = imgOpen & "/info_group_" & c & imgClose
			next
			
			info_group(1) = info_group(1) & "<br>" & session("groupCode") & ", " & session("groupName") & "."
	end if ' session("language") = "usa"
			
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner.asp'-->

<!--<p align='center'>session("language")=<%=session("language")%></p>-->

<div align="center"><center>
<table border="0" width="600" cellspacing="0" cellpadding="2">
  <tr>
<%
	for c = 1 to colSpan
		Response.Write("	<td><img src='../images/spacer.gif' height='1' width='" & tableWidth/colSpan & "'></td>" & chr(10))
	next
%></tr>
  <tr>
    <td valign="middle" colspan="<%=colSpan%>" class="fontLarge"><img src="../images/logo_inventories.gif" border="0" width="100" height="100" valign="top" align="left" hspace="16">&nbsp;<br><%=info_group(1)%><br>&nbsp;<br><%=info_group(2)%></td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
<%
	if session("asiAllowed") then
		Response.Write("	<td width='" & tableWidth/colSpan & "' align='middle'><a href='instrument.asp?lblVersion=13R'><img src='../images/lbl_asi.gif' alt='Take the L-BL ASI Inventory' border='0' width='160' height='110'></a><br>")
		Response.Write("<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='instrument.asp?lblVersion=13R' class='linkMed'>" & info_group(3) & "</a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></td>" & chr(10))
	end if
	
	if session("oasiAllowed") then
		Response.Write("	<td width='" & tableWidth/colSpan & "' align='middle'><a href='instrument.asp?lblVersion=13O'><img src='../images/lbl_oasi.gif' alt='Take the L-BL OASI Inventory' border='0' width='160' height='110'></a><br>")
		Response.Write("<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='instrument.asp?lblVersion=13O' class='linkMed'>" & info_group(4) & "</a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></td>" & chr(10))
	end if
	
	if session("assetAllowed") then
		Response.Write("	<td width='" & tableWidth/colSpan & "' align='middle'><a href='../asset/asset.asp'><img src='../images/lbl_asset.gif' alt='Take the L-BL ASSET Inventory' border='0' width='160' height='110'></a><br>")
		Response.Write("<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='../asset/asset.asp' class='linkMed'>" & info_group(5) & "</a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></td>" & chr(10))
	end if
	
%>
  <tr>
    </tr>
  <tr>
    <td colspan='<%=colSpan%>' align='middle'>&nbsp;<br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'></td>
  </tr>
</table>
</center></div>

<p align="center" class="fontMed"><%=info_group(7)%></p>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>
