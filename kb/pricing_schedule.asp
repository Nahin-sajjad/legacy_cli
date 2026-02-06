<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	if not session("passAccess") then Response.Redirect("../login.asp?task=logout")
	if not session("passAccess") and not session("memberAccess") then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")

'	+++++	Define page vars
	frameName = "kb"
	extraWidth = 10
	tableWidth = 600 - extraWidth
	colSpan = 2
	
	pageTitle = "CLI Pricing Schedule - Please Keep Confidential"
	linkedPageTitle = "<a href='codes_menu.asp' class='linkHeading'>" & pageTitle & "</a>&nbsp;"
	
	basePageTitle = "<a href='menu_kb.asp' class='linkHeading'>Knowledge Base:</a>&nbsp;"
	if not session("passAccess") then basePageTitle = "Knowledge Base:&nbsp;"
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
%>

<html>
<head>
<!--#include virtual='/ssi/responsive/head3.asp'-->
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
//	popup window opener 6/1/5
	var newPopupWindow
	function openPopupWindow(pageName,windowHeight,windowWidth) {
		
		if (!newPopupWindow || newPopupWindow.closed) {
			newPopupWindow=window.open( pageName ,'popup_window','scrollbars,resizable,status,height=' + windowHeight + ',width=' + windowWidth + ',screenX=260,screenY=160' );
			if (!newPopupWindow.opener) {
				newPopupWindow.opener = window;
				}
			} else {
				newPopupWindow.location.href = pageName;
				newPopupWindow.focus();
			}
		} // openPopupWindow
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style type="text/css">
<!--
.style2 {font-size: 10px}
.style5 {font-size: 12px; }
.style7 {font-size: 11px; }
.style8 {font-size: 12px; font-weight: bold; }
.style9 {font-size: 12; }
-->
</style>
</head>

<body>
<!--#include virtual='/ssi/navBarRC.asp'-->

<div align='center'><center>
<table class='tableStyle1m' width='<%=tableWidth+extraWidth%>' cellpadding='0' cellspacing='0'>
  <tr>
    <td align='left' height='26'><%=basePageTitle%><%=linkedPageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2m" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td colspan='<%=colSpan%>'><a href="/documents/CLI Pricing Schedule_Updated_7.27.17.pdf" target="_blank">Click here to download as PDF.</a></td>
  </tr>
<%	if session("passAccess") then %>
<%	end if	%>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
