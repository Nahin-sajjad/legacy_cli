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
	tableWidth = 790 - extraWidth
	colSpan = 2
	
	pageTitle = "CLI Conventions and Codes"
	linkedPageTitle = "<a href='codes_menu.asp' class='linkHeading'>" & pageTitle & "</a>&nbsp;"
	
	basePageTitle = "<a href='menu_kb.asp' class='linkHeading'>Knowledge Base:</a>&nbsp;"
	if not session("passAccess") then basePageTitle = "Knowledge Base:&nbsp;"
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
%>

<html>
<head>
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

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner_cprc.asp'-->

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
	<td colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="codes.asp?task=cm" class="linkMed">View college major / field codes</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="codes.asp?task=cc" class="linkMed">View citizenship / country codes</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="codes.asp?task=soc" class="linkMed">View SOC codes</a>&nbsp;-&nbsp;<a href="javascript:openPopupWindow('../instruments/lookup_soc.asp',400,620);" class="linkMed">SOC code lookup utility</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="codes.asp?task=naics" class="linkMed">View NAICS codes</a>&nbsp;-&nbsp;<a href="javascript:openPopupWindow('../instruments/lookup_naics.asp',400,620);" class="linkMed">NAICS lookup utility</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
<%	if session("passAccess") then %>
  <tr>
	<td colspan='<%=colSpan%>'><a href="../kb/" class="linkMed"><img src="../images/icon_spss.gif" width="18" height="18" border='0'></a>&nbsp;ASI SPSS template .sav file (SPSS Header)<br><font class='fontSmall'>**We need help with this. Please contact us if you are interested in helping to create this new ASI SPSS template.</font></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><a href="../kb/spss_blank_asi_template.sav" class="linkMed"><img src="../images/icon_spss.gif" width="18" height="18" border='0'>&nbsp;<b>OLD</b> ASI SPSS template .sav file (SPSS Header)</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><a href="../kb/codes.asp?task=spss" class="linkMed"><img src='../images/system/icon_system_home.gif' width="18" height="18" border='0'>&nbsp;View data file column and code chart</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><a href="../kb/codes.asp?task=spss&ver=o" class="linkMed"><img src='../images/system/icon_system_home.gif' width="18" height="18" border='0'>&nbsp;View <b>OLD</b> data file column and code chart</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><a href="../kb/codes.asp?task=codebook" class="linkMed"><img src="../images/system/icon_system_home.gif" width="18" height="18" border='0'>&nbsp;View Data File Code Book</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><a href="../kb/codes.asp?task=oldcodebook" class="linkMed"><img src="../images/system/icon_system_home.gif" width="18" height="18" border='0'>&nbsp;View <b>OLD</b> Data File Code Book</a></td>
  </tr>
  <tr>
	<td colspan='<%=colspan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
<%	end if	%>
<!--  <tr>
	<td colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="../kb/pricing_schedule.asp" class="linkMed">Inventory Pricing Schedule</a></td>
  </tr> -->
  <tr>
	<td colspan='<%=colspan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><a href="../kb/codes.asp?task=graphColors" class="linkMed"><img src="../images/system/icon_system_graphs.gif" width="18" height="18" border='0'>&nbsp;Polar graph colors</a></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
