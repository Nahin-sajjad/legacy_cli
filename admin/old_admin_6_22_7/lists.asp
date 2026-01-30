<%
'	3/23/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
'	if not session("passAccess") then Response.Redirect("login.asp?task=logout")

'	+++++	Define page vars
	frameName = "lists"
	tableWidth = 600
	colSpan = 3

	pageTitle = "Mailing lists"
	
	pageIconHtml = "<img src='../images/system/icon_system_emailer.gif' width='18' height='18' border='0'>"

%>
 
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle1a' width='<%=tableWidth%>' cellpadding='0' cellspacing='0'>
  <tr class='heading1'>
	<td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td align='left' height='26'><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td><!--  -->
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>
  <tr class='heading2'>
	<td colspan="<%=colSpan%>" height='22'>Mailing lists</td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="mailto:lcason@warrenmorrisltd.com,cartwrc@pdx.edu,helen_sims@infosentry.com,SSMIORR@aol.com,MHarrington@lmresearch.com,burgoon@uiuc.edu,sethomps@ad.uiuc.edu,cforeman@hawaii.edu,ragains@hawaii.edu,jeanlipman@earthlink.net,tkeefe_2000@yahoo.com,<%=application("adminEmail")%>" class="linkMed">certified practitioners</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>