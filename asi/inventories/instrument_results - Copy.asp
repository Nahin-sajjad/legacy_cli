<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	menuName = "inv"
	
'	+++++	Define page vars
	extraWidth = 10
	tableWidth = 680 - extraWidth
	colSpan = 2
	menuWidth = 230
	
	pageTitle = "What the results look like"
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
	<table class="fontMed" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth-menuWidth%>">
	  <tr>
		<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
		<td width="<%=tableWidth-20-menuWidth%>"><img src="../images/spacer.gif" width="<%=tableWidth-20-menuWidth%>" height="1"></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>">
		<div style="background: url(../images/background_block_asi.jpg) no-repeat;padding-top:2px; padding-left:2px;">The results for the <strong><em>Individual Inventory</em></strong> <i><b>(ASI)</b></i> are 
            presented as a polar graph with narrative feedback that describes an 
            individual's <a href="../asi/connective_leadership.asp" class="linkMed">Connective Leadership</a> Profile. The feedback 
            details the behavioral styles that the individual calls upon most 
            frequently, as well as those that the individual seldom uses. The 
            narrative describes the strengths and drawbacks of the frequently 
            used styles, as well as the benefits the individual foregoes by 
            failing to use the remaining styles.<br>
            <a href='instrument_sample_asi.asp' class='linkMed'><img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'><b>Click here to view sample ASI results</b></a></div></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>" align='center'><a href='../asi/instrument_sample_asi.asp'><img src="../images/icon_results_page1.gif" width="100" height="110" class='imageStyle1' border='0'></a><a href='../asi/instrument_sample_asi.asp#graph'><img src="../images/spacer.gif" width="10" height="10" border='0'><img src="../images/icon_results_page2.gif" width="100" height="110" class='imageStyle1' border='0'><img src="../images/spacer.gif" width="10" height="10" border='0'></a><a href='../asi/instrument_sample_asi.asp#text1'><img src="../images/icon_results_page3.gif" width="100" height="110" class='imageStyle1' border='0'><img src="../images/spacer.gif" width="10" height="10" border='0'></a><a href='../asi/instrument_sample_asi.asp#text2'><img src="../images/icon_results_page4.gif" width="100" height="110" class='imageStyle1' border='0'></a></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>"><div style="background: url(../images/background_block_oasi.jpg) no-repeat;padding-top:2px; padding-left:2px;">The results for the <em><strong>Organizational 
            Inventory</strong></em> <i><b>(OASI)</b></i> are presented as a polar graph with narrative 
            feedback describing the leadership behaviors that the organization 
            rewards, as well as those behaviors it tends to disregard.<br>
            <a href='instrument_sample_oasi.asp' class='linkMed'><img src='../images/system/icon_system_oasi.gif' width='18' height='18' border='0'><b>Click here to view sample OASI results</b></a><div align='center'><a href='../asi/instrument_sample_oasi.asp' class='linkMed'><img src="../images/icon_results_page1.gif" width="100" height="110" class='imageStyle1' border='0'><img src="../images/spacer.gif" width="10" height="10" border='0'></a><a href='../asi/instrument_sample_oasi.asp#graph'><img src="../images/icon_results_page2_oasi.gif" width="100" height="110" class='imageStyle1' border='0'><img src="../images/spacer.gif" width="10" height="10" border='0'></a><a href='../asi/instrument_sample_oasi.asp#text1'><img src="../images/icon_results_page3.gif" width="100" height="110" class='imageStyle1' border='0'><img src="../images/spacer.gif" width="10" height="10" border='0'></a><a href='../asi/instrument_sample_oasi.asp#text2'><img src="../images/icon_results_page4.gif" width="100" height="110" class='imageStyle1' border='0'></a></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>"><div style="background: url(../images/background_block_asset.jpg) no-repeat;padding-top:2px; padding-left:2px;">The results for the<b><i> Achieving Styles Situational Evaluation Technique (ASSET)</i></b> are presented as a polar graph describing the unique combination of leadership 
            behaviors required for successfully completing any specific task or 
            project.<br>
            <a href='instrument_sample_asset.asp' class='linkMed'><img src='../images/system/icon_system_asset.gif' width='18' height='18' border='0'><b>Click here to view sample ASSET results</b></a><div align='center'><a href='../asi/instrument_sample_asset.asp' class='linkMed'><img src="../images/icon_results_page1.gif" width="100" height="110" class='imageStyle1' border='0'><img src="../images/spacer.gif" width="10" height="10" border='0'></a><a href='../asi/instrument_sample_asset.asp#graph'><img src="../images/icon_results_page2_asset.gif" width="100" height="110" class='imageStyle1' border='0'></a><img src="../images/spacer.gif" width="10" height="10" border='0'></a><a href='../asi/instrument_sample_asset.asp#text1'><img src="../images/icon_results_page3.gif" width="100" height="110" class='imageStyle1' border='0'><img src="../images/spacer.gif" width="10" height="10" border='0'></a><a href='../asi/instrument_sample_asset.asp#text2'><img src="../images/icon_results_page4.gif" width="100" height="110" class='imageStyle1' border='0'></a></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>">
			<div>The Connective Leadership Institute processes the Inventories and allows
			individuals to view and print out their own results. For consultants
			accredited by the Connective Leadership Institute who wish to receive the results
			for later return to their own clients, arrangements may be made through the
			Institute</div></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>"><a href="instrument_results_view.asp" class="linkMed" onMouseOver="iconNextStep.src=icon_arrow_hover.src" onMouseOut="iconNextStep.src='../images/system/icon_arrow.gif'"><img name="iconNextStep" src="../images/system/icon_arrow.gif" width="32" height="30" align="left" border="0" style="margin-right: 6px;"><b>Learn more,<br>How to view the results</b></a></td>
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