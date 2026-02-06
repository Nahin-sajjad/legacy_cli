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
	
	pageTitle = "How the Model and Inventories can be used"
	basePageTitle = "<a href='instrument_overview.asp' class='linkHeading'>Inventories:</a>&nbsp;"
	
	pageIconHtml = "<img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_oasi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_asset.gif' width='18' height='18' border='0'>"
	
	dim info(12)
	info(7) = "By using the Inventories in various combinations,<br>individuals can examine the fit between:"
	info(8) = "Their own leadership profiles and the leadership expectations and reward structure of their organization;"
	info(9) = "Their view of themselves and other people's perceptions of them;"
	info(10) = "Their own leadership profile and those of their colleagues;"
	info(11) = "The leadership demands of any given task, project, or situation and the leadership capabilities that they and others bring to the table."
	info(8) = "<ul><li>" & info(8) & "</li><li>" & info(9) & "</li><li>" & info(10) & "</li><li>" & info(11) & "</li></ul>"' create ordered list
	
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
		<td colspan='<%=colSpan%>'><b><%=info(7)%></b><br><%=info(8)%></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><b>The Connective Leadership/Achieving Styles Model and Inventories can be used to improve:</b><ul>
		<li>An individual’s Connective Leadership capacity</li><img src="../images/miniconnectivemodel.gif" align="right" WIDTH="120" HEIGHT="120">
		<li>Individual and organizational fit and effectiveness</li>
		<li>Intra-organizational communication</li>
		<li>Organizational culture and merging cultures</li>
		<li>Diversity in an interdependent world</li>
		<li>Executive coaching</li>
		<li>“Hot Groups” </li>
		<li>Interpersonal and inter-group conflicts</li>
		</ul>&nbsp;<br>
		</td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'>By aggregating the profiles of the 
            individuals in any group, the Inventory can provide a Connective 
            Leadership Group Profile. Composite polar graphs can also be developed to 
            display the profile of an entire group or any subgroup (e.g., male, 
            female, senior or mid-level managers, etc.) within it.</td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><img src="../images/spacer.gif" width="10" height="10"></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><a href="instrument_results.asp" class="linkMed" onMouseOver="iconNextStep.src=icon_arrow_hover.src" onMouseOut="iconNextStep.src='../images/system/icon_arrow.gif'"><img name="iconNextStep" src="../images/system/icon_arrow.gif" width="32" height="30" align="left" border="0" style="margin-right: 6px;"><b>Learn more,<br>What the results look like</b></a></td>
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