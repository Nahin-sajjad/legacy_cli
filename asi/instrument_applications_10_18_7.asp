<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	menuName = "app"'"inv"
	
'	+++++	Define page vars
	extraWidth = 10
	tableWidth = 680 - extraWidth
	colSpan = 2
	menuWidth = 240
	
	pageTitle = "How the Model and Inventories have been used"
	basePageTitle = "<a href='instrument_overview.asp' class='linkHeading'>Inventories:</a>&nbsp;"
	
	pageIconHtml = "<img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_oasi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_asset.gif' width='18' height='18' border='0'>"

%>
<html>
<head><!-- 4/20/1 : ver 7.0 : K.M.S -->
<title><%=application("baseTitle")%><a href="http://august/ConnectiveLeadership/asi/instrument_how_used.asp" class="linkMed">How the Model and Inventories have been used</a></title>
<meta name="description" content="The <%=application("companyName")%>How the Achieving Styles and Connective Leadership models and Inventories have been used in the past">
<meta name="keywords" content="Achieving,Styles,Institute,Training,Individual,Organizational,Achieving Styles,Inventories,ASI,OASI,Connective,Leadership,model">

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>
<%
'	signUpHtml = "<a href='group_request.asp' class='linkMed'><img src='../images/system/icon_check.gif' width='18' height='18' border='0'>&nbsp;<b>Click here to request a study group</b></a>."
	signUpHtml = "<a href='account_login.asp?task=request' class='linkMed'><img src='../images/system/icon_check.gif' width='18' height='18' border='0'>&nbsp;<b>Click here to request a study group</b></a>"
	logInHtml = "<a href='account_login.asp' class='linkMed'><img src='../images/system/icon_system_intranet.gif' width='18' height='18' border='0'>&nbsp;<b>ASI Practitioner's Resource Center Log In</b></a>"
%>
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
<!--
  <tr>
	<td valign="top" class="fontMed" colspan="2">How Your Group or Organization Would Benefit from Connective Leadership:<br>&nbsp;</td>
  </tr>-->
  <tr>
	<td valign="top" class="fontMed" colspan="2">The Achieving Styles associated with Connective Leadership are the underlying, pragmatic behavioral strategies individuals use to achieve personal and organizational goals. Developing access to the full repertoire of Achieving Styles, as well as diagnosing the appropriate combination of styles for specific circumstances, can spell the difference between success and failure. <br>&nbsp;</td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2">The Connective Leadership Institute can help your group maximize their Connective Leadership skills. A thorough understanding of Connective Leadership and Achieving Styles, coupled with the administration of instruments for measuring and analyzing organizational members' Achieving Styles, will increase participants'effectiveness, and improve organizational productivity.<br>&nbsp;</td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2">How the Connective Leadership Model and Achieving Styles Inventories can be Used<br>&nbsp;</td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2">To See Recent Applications of the Achieving Styles Inventories in various organizational settings, Click Here...</td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2"><ul>
	<li><b>Project 1...</b></li>
	<li><b>Project 2...</b></li>
	<li><b>Project 3...</b></li></ul>
	</td>
  </tr>
  <!--
  University/Academic Settings, Private Sector, Public/Non-Profit Sector.
  -->
  <!--
  <tr>
	<td valign="top" class="fontMed" colspan="2">&nbsp;<br><font class="fontHeading">More information about the Inventories:</font></td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="../asi/instrument_how_used.asp" class="linkMed">How the Model and Inventories can be used</a></td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="../asi/instrument_background.asp" class="linkMed">Background on the Achieving Styles Model and Inventories</a></td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="../asi/instrument_cost.asp" class="linkMed">Cost of Achieving Styles services and Inventories</a></td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2"><br>&nbsp;<%=signUpHtml%><br>&nbsp;</td>
  </tr>
  -->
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