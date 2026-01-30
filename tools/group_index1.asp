<%
	menuName = "groups"
	tableWidth = 670
	
'	if not session("passAccess") and not session("memberAccess")then Response.Redirect("account_login.asp?task=logout")

%>
<html>
<head><!-- 4/20/1 : ver 7.0 : K.M.S -->
<title><%=application("baseTitle")%>2007 Certification Training Seminar</title>
<meta name="description" content="The <%=application("companyName")%> 2007 intensive Certification Training Seminar in the use of the Individual and Organizational Achieving Styles Inventories (ASI/OASI) and the Achieving Styles and Connective Leadership models">
<meta name="keywords" content="Achieving,Styles,Institute,intensive,Certification,Training,Seminar,Individual,Organizational,Achieving Styles,Inventories,ASI,OASI,Connective,Leadership,model">

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>
<%
'	signUpHtml = "<a href='group_request.asp' class='linkMed'><img src='../images/system/icon_check.gif' width='18' height='18' border='0'>&nbsp;<b>Click here to request a study group</b></a>."
	signUpHtml = "<a href='account_login.asp?task=request' class='linkMed'><img src='../images/system/icon_check.gif' width='18' height='18' border='0'>&nbsp;<b>Click here to request a study group</b></a>"
	logInHtml = "<a href='account_login.asp' class='linkMed'><img src='../images/system/icon_system_intranet.gif' width='18' height='18' border='0'>&nbsp;<b>CLI Certified Practitioners' Resource Center Log In</b></a>"
%>
<body background="../images/background.gif">

<!--#include virtual='/ssi/banner_cprc.asp'-->

<div align="center"><center>
<table class="tableStyle2m" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
    <td width="160"><img src="../images/spacer.gif" width="160" height="2"></td>
    <td width="<%=tableWidth-160%>"><img src="../images/spacer.gif" width="<%=tableWidth-160%>" height="2"></td>
  </tr>
  <tr>
	<td valign="top" colspan="2" class="fontMed"><font class="fontHeading"></font><img src="../images/seminar_2007_map.gif" align="right" WIDTH="60" HEIGHT="102">To begin using the Achieving Styles Inventories, you will need to request a study group.
	<br>&nbsp;<br>Study groups are comprised of organizational members who are interested in identifying and improving their connective leadership Achieving Styles.</td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2"><font class="fontHeading">Who should request a study group:</font><ul>
	<li>Organizational leaders at every level</li>
	<li>Internal and external organizational consultants</li>
	<li>Human resource and personnel specialists</li>
	<li>Executive coaches</li>
	<li>Professional counselors and therapists</li></ul>
	</td>
  </tr>
  <!--
	<td valign="top" class="fontMed" colspan="2"><%=signUpHtml%><br>&nbsp;</td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2">A thorough understanding of Connective Leadership and Achieving Styles, as well as the instruments for measuring and analyzing them, will increase organizational leaders&#146; and other members&#146; effectiveness, as well as the innovativeness and productivity of organizations.</td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2">&nbsp;<br><font class="fontHeading">How the Model and Inventories have been used:</font></td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="../asi/instrument_applications.asp" class="linkMed">View projects that have used the ASI Models and Inventories in the past</a></td>
  </tr>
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
  </tr>-->
  <tr>
	<td valign="top" class="fontMed" colspan="2"><%=signUpHtml%><br>&nbsp;<br><%=logInHtml%></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>