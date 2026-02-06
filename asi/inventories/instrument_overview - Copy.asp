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
	menuWidth = 230
	
	pageTitle = "The four Achieving Styles Inventories"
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
	<table class='fontMed' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth-menuWidth%>">
	  <tr>
		<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
		<td width="<%=tableWidth-20-menuWidth%>"><img src="../images/spacer.gif" width="<%=tableWidth-20-menuWidth%>" height="1"></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'>The Connective Leadership Institute has developed four inventories, or instruments, for measuring Achieving Styles and <a href="../asi/connective_leadership.asp" class="linkMed">Connective Leadership</a> profiles:</td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'>
    <!--<font class="fontHeading"><font color="#0000ff">The three Achieving Styles Inventories:</font></font><br>-->
      <!--<font class="fontLarge">For the Individual</font>-->
      		<div style='background: url(../images/background_block_asi.jpg) no-repeat;padding-top:2px; padding-left:2px;'><b>The <i>Achieving Styles Individual Leadership Inventory (ASI):</i></b><br>Measures the leadership behaviors that individuals use to accomplish their goals. 
            There are nine leadership behaviors the <b><i>Individual Inventory</i></b> identifies and when taken together they constitute an individual's 
            <a href="../asi/connective_leadership.asp" class="linkMed">Connective Leadership</a> Profile.<br>&nbsp;<br>&nbsp;</div>
			<!--<font class="fontLarge">For the Organization</font>-->
            <div style='background: url(../images/background_block_oasi.jpg) no-repeat;padding-top:2px; padding-left:2px;'><b>The <i>Achieving Styles Organizational Inventory (OASI):</i></b><br>Measures the leadership behaviors that an organization rewards. Used in conjunction with the <i><b>ASI</b></i>, the <i><b>Organizational 
            Inventory</b></i> can determine the fit between an individual's 
            leadership behavior and the leadership behavior valued and rewarded 
            by a particular organization.<!-- The <i><b>OASI</b></i> also may be used as a measure of 
            organizational culture by providing a picture of the degree to which 
            the organization values the various behaviors that constitute 
            Connective Leadership.--></div>
      &nbsp;<br><!-- &nbsp;<br><font class="fontLarge">For the Situation, Task or Project</font>-->

      		<div style='background: url(../images/background_block_asset.jpg) no-repeat;padding-top:2px; padding-left:2px;'><b>The <i>Achieving Styles Situational Evaluation Technique (ASSET):</i></b><br>
			Measures a specific task or 
            project in terms of the leadership behaviors that are necessary for 
            success. Used in conjunction with the <em><b>ASI,</b> </em><i><b>ASSET</b></i> can aid in the selection of the 
            appropriate individuals to participate in any particular task or project.<br>&nbsp;</div>
            <div style='background: url(../images/background_block_360.jpg) no-repeat;padding-top:2px; padding-left:2px;'><b>The <i>Achieving Styles 360&deg; Feedback Inventory (ASI360):</i></b><br>
            Measures the individual Achieving Styles Profile of a focal person and the
            perceptions of that focal person's Achieving Styles Profile as seen by
            relevant peers, colleagues, direct reports, supervisors, clients/customers,
            acquaintances, etc. The <em><b>ASI360</b></em> is useful in executive and leadership
            coaching, as well as in conflict management situations.<br>&nbsp;</div></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><img src="../images/spacer.gif" width="10" height="10"></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><a href="instrument_results.asp" class="linkMed" onMouseOver="iconNextStep.src=icon_arrow_hover.src" onMouseOut="iconNextStep.src='../images/system/icon_arrow.gif'"><img name="iconNextStep" src="../images/system/icon_arrow.gif" width="32" height="30" align="left" border="0" style="margin-right: 6px;"><b>Learn more,<br>What the results look like</b></a></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><img src="../images/spacer.gif" width="10" height="10"></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><a href="../tools/group_index.asp" class="linkMed" onMouseOver="iconGroupStep.src=icon_arrow_hover.src" onMouseOut="iconGroupStep.src='../images/system/icon_arrow.gif'"><img name="iconGroupStep" src="../images/system/icon_arrow.gif" width="32" height="30" align="left" border="0" style="margin-right: 6px;"><b>Learn more,<br>Request a study group</b></a></td>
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