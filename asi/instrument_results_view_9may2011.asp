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
	
	pageTitle = "How to view the results"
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
<table class='fontMed' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td valign='top'>
	<table class='tableStyle2m' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth-menuWidth%>">
	  <tr>
		<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
		<td width="<%=tableWidth-20-menuWidth%>"><img src="../images/spacer.gif" width="<%=tableWidth-20-menuWidth%>" height="1"></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><a href='../asi/instrument_sample_asi.asp'><img src="../images/icon_results_page1.gif" width="100" height="110" align='right' border='0'></a>Results for both the <strong><em>Individual Inventory</em></strong> <i><b>(ASI)</b></i> and <em><strong>Organizational Inventory</strong></em> <i><b>(OASI)</b></i> are available immediately after an Inventory is submitted if that feature has been enabled for your group.

		<br>&nbsp<br>If you are part of a group that is allowed to view your results online there will be a link to 'View the<a href='../asi/instrument_sample_asi.asp#graph'><img src="../images/icon_results_page2.gif" width="100" height="110" align='right' border='0'></a>Results Now' on the confirmation page that appears when section 3 of the Inventory is completed.
		<br>&nbsp<br>A copy of the results will also be emailed to you if you provided an email address in section 1 of the Inventory.
		<br>&nbsp<br><a href='../asi/instrument_sample_asi.asp#text1'><img src="../images/icon_results_page3.gif" width="100" height="110" align='right' border='0'></a>You may <a href='../instruments/login_inventory.asp?passLevel=results' class='linkMed'>log in to the ASI website and view your results</a> at any time.  Your ASI ID# is required to log in and view the results.  If your ASI ID# is not available you may <a href='../asi/instrument_results_id.asp' class='linkMed'>request an ASI ID# to view results from the Institute</a>.
		</td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><img src="../images/spacer.gif" width="10" height="10"></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>"><a href="instrument_take.asp" class="linkMed" onMouseOver="iconNextStep.src=icon_arrow_hover.src" onMouseOut="iconNextStep.src='../images/system/icon_arrow.gif'"><img name="iconNextStep" src="../images/system/icon_arrow.gif" width="32" height="30" align="left" border="0" style="margin-right: 6px;"><b>Learn more,<br>How to use an Achieving Styles Inventory</b></a></td>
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