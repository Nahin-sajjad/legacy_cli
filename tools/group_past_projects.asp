<%
	menuName = "groups"
	tableWidth = 670
	
'	if not session("passAccess") and not session("memberAccess")then Response.Redirect("account_login.asp?task=logout")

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
<body>

<!--#include virtual='/ssi/banner_cprc.asp'-->

<div align="center"><center>
<table class="tableStyle2m" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
    <td width="160"><img src="../images/spacer.gif" width="160" height="2"></td>
    <td width="<%=tableWidth-160%>"><img src="../images/spacer.gif" width="<%=tableWidth-160%>" height="2"></td>
  </tr>
  <tr>
	<td valign="top" colspan="2" class="fontMed"><font class="fontHeading">How the Model and Inventories have been used</font></td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2">&nbsp;<br>ASI clients come from different fields and backgounds:<br>&nbsp;</td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2"><ul>
	<li>students</li>
	<li>organizational consultants</li>
	<li>human resource and personnel specialists</li>
	<li>executive coaches</li>
	<li>professional counselors and therapists </li></ul>
	</td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2">A collection of 'White Papers' describing different ways that researchers and consultants have used the Achieving Styles Models in the past are available.<br>&nbsp;</td>
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2"><ul>
	<li><b>Project 1...</b></li>
	<li><b>Project 2...</b></li>
	<li><b>Project 3...</b></li></ul>
	</td>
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
  </tr>
  <tr>
	<td valign="top" class="fontMed" colspan="2"><br>&nbsp;<%=signUpHtml%><br>&nbsp;</td>
  </tr>

</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>