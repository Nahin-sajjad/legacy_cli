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
	
	pageTitle = "How to take an Achieving Styles Inventory online"
	basePageTitle = "<a href='instrument_overview.asp' class='linkHeading'>Inventories:</a>&nbsp;"
	
	pageIconHtml = "<img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_oasi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_asset.gif' width='18' height='18' border='0'>"
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<meta name="description" content="">
<meta name="keywords" content="">

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner.asp'-->

<div align='center'><center>
<table class='tableStyle1m' width='<%=tableWidth+extraWidth%>' cellpadding='0' cellspacing='0'>
  <tr>
    <td align='left' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class='fontMed' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td valign='top'>
	<table class='tableStyle2m' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth-menuWidth%>">
	  <tr>
		<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
		<td width="<%=tableWidth-20-menuWidth%>"><img src="../images/spacer.gif" width="<%=tableWidth-20-menuWidth%>" height="1"></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><p><img src="../images/check.gif" width="20" height="20"> Individuals associated with a group who have been assigned a username and password can <a href="../instruments/login_inventory.asp?passLevel=inventory.asp" class="linkMed">click here</a>.</p>
		<p><img src="../images/check.gif" width="20" height="20"> Individuals not associated with a group can not take the Inventory at this time. We regret this inconvenience and are working to make the Inventories available to the public shortly.<!--and interested in using an Inventory to learn about yourself or about your employer <a href="info_personal.asp" class='linkMed'>click here</a>.<br>&nbsp;</p>      -->
      <p align="center">Do you need help?<br>The <a href="../instruments/faq_asi.asp" class="linkMed">frequently asked questions</a> page lists common questions and their solutions.</p>
    </dir>
    </td>
  </tr>

	  <tr>
		<td colspan='<%=colSpan%>'><img src="../images/spacer.gif" width="10" height="10"></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><a href="instrument_background.asp" class="linkMed" onMouseOver="iconNextStep.src=icon_arrow_hover.src" onMouseOut="iconNextStep.src='../images/system/icon_arrow.gif'"><img name="iconNextStep" src="../images/system/icon_arrow.gif" width="32" height="30" align="left" border="0" style="margin-right: 6px;"><b>Learn more,<br>Background of the ASI Models and Inventories</b></a></td>
	  </tr>
	</table>
	</td>
	<td valign='top' width="<%=extraWidth%>"><img src="../images/spacer.gif" width="<%=extraWidth%>" height="2"></td>
	<td valign='top'><!--#include file='instrument_nav.asp'--></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>