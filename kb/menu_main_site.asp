<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("../login.asp?task=logout")

'	+++++	Define page vars
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Main Site Links"
	
	pageIconHtml = "<img src='../images/system/icon_system_home.gif' width='18' height='18' border='0'>"

%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">
		
</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class='tableStyle2a' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
    <td width="20"><img src="../images/spacer.gif" width="20" height="1"></td><!--  -->
	<td width="<%=tableWidth-100%>"><img src="../images/spacer.gif" width="<%=tableWidth-100%>" height="1"></td><!--  -->
	<td width="80"><img src="../images/spacer.gif" width="80" height="1"></td><!--  -->
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageIconHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colspan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td><a href="../index.asp" class="linkMed" target="_parent">View the <%=application("companyName")%> home page</a> without logging out of the administrative area.  A link back to the administrative area will appear in the footer of all main site pages.<br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td><a href="../admin/stats.asp" class="linkMed">View web visitor stats</a>. The number of unique visitors and book purchases are recorded and can be viewed here.<br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
	<td><a href="http://smarterstats2.webcontrolcenter.com/Login.aspx" target="_blank" class="linkMed">Use SmarterStats</a> to view detailed <%=application("domainName")%> web site statistics.  To log in to the SmarterStats tool use 1156 for the server ID, website for the username and stats for the password.<br>&nbsp;</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>

