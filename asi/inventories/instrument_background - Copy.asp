<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	menuName = "inv"
	
'	+++++	Define page vars
	extraWidth = 10
	tableWidth = 680 - extraWidth
	colSpan = 2
	menuWidth = 240
	
	pageTitle = "Background"
	basePageTitle = "<a href='instrument_overview.asp' class='linkHeading'>Inventories:</a>&nbsp;"
	
	pageIconHtml = "<img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_oasi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_asset.gif' width='18' height='18' border='0'>"
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<meta name="description" content>
<meta name="keywords" content>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner.asp'-->

<div align="center"><center>
<table class="tableStyle1m" width="<%=tableWidth+extraWidth%>" cellpadding="0" cellspacing="0">
  <tr>
    <td align="left" height="26"><%=basePageTitle%><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="fontMed" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td valign="top">
	<table class="tableStyle2m" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth-menuWidth%>">
	  <tr>
		<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
		<td width="<%=tableWidth-20-menuWidth%>"><img src="../images/spacer.gif" width="<%=tableWidth-20-menuWidth%>" height="1"></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>"><img style="border:1px #666666 solid;" src="../images/logo_asi_clouds.jpg" align="right" width="90" height="80">The <i> L-BL Individual Achieving Styles Inventory</i>  (ASI), measures nine behavioral strategies that individuals use to achieve their goals.
		<br>&nbsp;<br>The <i> L-BL Organizational Achieving Styles Inventory</i> (OASI), measures the behavioral strategies that organizations reward.
		<br>&nbsp;<br>Fourteen versions of the Achieving Styles Inventory (ASI) have been developed and tested over the past 30 years. In 1983, we decided that ASI Version 13R had the soundest psychometric properties, and, since then, we have used ASI Version 13R exclusively.
		<br>&nbsp;<br>Although the total database exceeds 40,000 cases, the current database in use includes approximately 25,000 cases, all of which have been collected since 1983 using ASI Version 13R.
		<br>&nbsp;<br>The Inventories were developed by Jean Lipman-Blumen, Thornton F. Bradshaw Professor of Public Policy and Professor of Organizational Behavior, at the Peter F. Drucker and Masatoshi Ito Graduate School of Management, Claremont Graduate University, and Harold J. Leavitt, Walter Kenneth Kilpatrick Professor of Organizational Behavior and Psychology Emeritus, at the Graduate School of Business, Stanford University.
		<br>&nbsp;</td>

	  <tr>
		<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>"><a href="instrument_cost.asp" class="linkMed" onMouseOver="iconNextStep.src=icon_arrow_hover.src" onMouseOut="iconNextStep.src='../images/system/icon_arrow.gif'"><img name="iconNextStep" src="../images/system/icon_arrow.gif" width="32" height="30" align="left" border="0" style="margin-right: 6px;"><b>Learn more,<br>How much do the Inventories cost?</b></a></td>
	  </tr>
	</table>
	</td>
	<td valign="top" width="<%=extraWidth%>"><img src="../images/spacer.gif" width="<%=extraWidth%>" height="2"></td>
	<td valign="top"><!--#include file='instrument_nav.asp'--></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>