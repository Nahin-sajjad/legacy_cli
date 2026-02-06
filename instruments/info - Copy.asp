<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

'	if session("passAccess") <> "Yes" then session("passAccess") = ""
	Session.Timeout = 15' reset

	menuName = "inv"

	if Request.QueryString("task") = "error" then
		%>	<!--#include virtual="/ssi/reset_sessions.asp"--><%
	end if
	
	if Request.QueryString("language") <> "" then session("language") = Request.QueryString("language")
	
	if session("language") = "" or isNull(session("language")) then session("language") = "usa"

	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language") & "/"
	imgClose = ".gif' border='0'>"
	
	textCount = 20
	dim info()
	redim info(textCount)
	if session("language") = "usa" then
		info(1) = "<b>Achieving styles are the behavioral strategies that an individual characteristically uses to accomplish his or her goals.</b>"
		info(2) = "<b>Four Achieving Styles Instruments have been developed to<br>address <a href='../asi/connective_leadership.asp' class='linkMed'>Connective Leadership</a> and its underlying behaviors;</b>"
		info(3) = "1) The first instrument, the L-BL Achieving Styles Inventory (ASI), measures the strength of the nine related Achieving Styles that constitute an individual's connective leadership profile."
		info(4) = "2) The second, the L-BL Organizational Achieving Styles Inventory (OASI), measures the Achieving Styles that an organization values and rewards."
		info(5) = "3) The third instrument, the Achieving Styles Situational Evaluation Technique (ASSET), assesses the Achieving Styles most needed to accomplish a particular task or project."
		info(7) = "4) The fourth instrument, the Achieving Styles 360&deg; Feedback Inventory (ASI360), measures the individual Achieving Styles Profile of a focal person and the perceptions of that focal person's Achieving Styles Profile as seen by relevant peers, colleagues, direct reports, supervisors, clients/customers, acquaintances, etc."
		info(6) = "All four instruments are based on the L-BL Model of Achieving Styles that serves as the behavioral foundation for Connective Leadership. These instruments have been developed over thirty years of research, including fourteen revisions, and more than 25,000 cases from the U.S. and other countries."
		
'		info(8) = "By using these instruments in various combinations,<br>individuals can examine the fit between:"
'		info(8) = "Their own leadership profiles and the leadership expectations and reward structure of their organization;"
'		info(9) = "Their view of themselves and other people's perceptions of them;"
'		info(10) = "Their own leadership profile and those of their colleagues;"
'		info(11) = "The leadership demands of any given task, project, or situation and the leadership capabilities that they and others bring to the table."
'		info(8) = "<ul><li>" & info(8) & "</li><li>" & info(9) & "</li><li>" & info(10) & "</li><li>" & info(11) & "</li></ul>"' create ordered list
		
		info(12) = "&nbsp;<br>Would you like to:"
		info(13) = "Use an Inventory as part of a pre-paid group&nbsp;&nbsp;<font face='arial' size='1'>( A password is assigned to you )</font>"
		info(14) = "Use an Inventory for your own personal interest"
		info(15) = "View your ASI or OASI results if you've used an Inventory before"
		info(16) = "View your ASSET results if you've used the ASSET before"
		info(17) = "Learn more about the Achieving Styles Inventories"
		info(18) = "Logout from group " & session("groupCode")
		info(19) = "Logout from results viewing"
		info(20) = "<font color='#990000'>There has been an error using the Inventory.</font><br>&nbsp;<br>The error is most likely due to using the 'back' button<br>in your browser or not completing the inventory in 60 minutes.<br>Please try again.<br>&nbsp;"
		else
			for c = 1 to textCount
				info(c) = imgOpen & "/info_" & c & imgClose
			next
			
	'		info(7) = info(7) & "<br>"
	'		info(8) = info(8) & "<br>" & info(9) & "<br>" & info(10) & "<br>" & info(11)
			info(18) = info(18) & " " & session("groupCode")
		
	end if ' session("language") = "usa"
			
%>
<html>
<head>
<title>CLI - Instruments to measure behavior for leadership and management training</title>
<meta name="description" content="Connective Leadership Institute - Prof. Jean Lipman-Blumen - The Connective Edge">
<meta name="keywords" content="Achieving Styles - achieving - connective leadership - connective - leadership - edge - jean - lipman - blumen - sociology - behaviors - job satisfaction - psycology - interdependent - connective era - organizational - ASI - OASI - ASSAI - inventory - instrument">

<script language="javascript">
<!--

	var gem_green = new Image (17,20); gem_green.src = "../images/gem_green.gif";
	var gem_orange = new Image (17,20); gem_orange.src = "../images/gem_orange.gif";

//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner.asp'-->

<!--<p align='center'>session("language")=<%=session("language")%></p>-->

<div align="center"><center>
<table class='tableStyle2m' border="0" cellpadding="2" cellspacing="0" width="680">
  <tr>
	<td><img src="images/spacer.gif" height="1" width="50"></td>
	<td><img src="images/spacer.gif" height="1" width="50"></td>
	<td><img src="images/spacer.gif" height="1" width="500"></td>
  </tr>
<%	if Request.QueryString("task") = "error" then
		Response.Write("<tr><td colspan='3' align='center' class='fontLarge'>" & info(20) & "<br><img src='../images/spacer_h1.gif' width='680' height='2'><br>&nbsp;</td></tr>")
	end if
%></table>
<div style="background-image:url(../newdesign/greefies/images/left_content_bg_angle.jpg); background-repeat:no-repeat; width:680px;">
<table border="0" cellpadding="2" cellspacing="0" width="680">
  <tr>
    <td align="left" class="fontMed" valign="top" colspan="2"><b><%=info(12)%></b></td><!-- would you like to:-->
    </tr>
  <tr>
	<td align="right" width="100px"><a href="login_inventory.asp?passLevel=inventory" onMouseOver="gemC.src=gem_green.src" onMouseOut="gemC.src=gem_orange.src"><img src="../images/gem_orange.gif" width="17" height="20" name="gemC" border="0"></a>&nbsp;</td>
	<td colspan="2"><a href="login_inventory.asp?passLevel=inventory" onMouseOver="gemC.src=gem_green.src" onMouseOut="gemC.src=gem_orange.src" class="linkMed"><%=info(13)%></a></td>
  </tr>
  <!--  <tr>	<td align="right"><a href="info_personal.asp" onMouseOver="gemD.src=gem_green.src" onMouseOut="gemD.src=gem_orange.src"><img src="../images/gem_orange.gif" width="17" height="20" name="gemD" border='0'></a>&nbsp;</td>	<td colspan='2'><a href="info_personal.asp" onMouseOver="gemD.src=gem_green.src" onMouseOut="gemD.src=gem_orange.src" class="linkMed"><%=info(14)%></a></font></td>  </tr>  -->
  <tr>
	<td align="right"><a href="results.asp?passLevel=results" onMouseOver="gemF.src=gem_green.src" onMouseOut="gemF.src=gem_orange.src"><img src="../images/gem_orange.gif" width="17" height="20" name="gemF" border="0"></a>&nbsp;</td>
	<td colspan="2"><a href="login_inventory.asp?passLevel=results" onMouseOver="gemF.src=gem_green.src" onMouseOut="gemF.src=gem_orange.src" class="linkMed"><%=info(15)%></a></font></td>
  </tr><!--  <tr>	<td align="right"><a href="results.asp?passLevel=assetResults" onMouseOver="gemAsset.src=gem_green.src" onMouseOut="gemAsset.src=gem_orange.src"><img src="../images/gem_orange.gif" width="17" height="20" name="gemAsset" border='0'></a>&nbsp;</td>	<td colspan='2'><a href="results.asp?passLevel=assetResults" onMouseOver="gemAsset.src=gem_green.src" onMouseOut="gemAsset.src=gem_orange.src" class="linkMed"><%=info(16)%></a></font></td>  </tr>-->
  <tr>
	<td align="right"><a href="../asi/instrument_overview.asp" onMouseOver="gemA.src=gem_green.src" onMouseOut="gemA.src=gem_orange.src"><img src="../images/gem_orange.gif" width="17" height="20" name="gemA" border="0"></a>&nbsp;</td>
	<td colspan="2"><a href="../asi/instrument_overview.asp" onMouseOver="gemA.src=gem_green.src" onMouseOut="gemA.src=gem_orange.src" class="linkMed"><%=info(17)%></a></font></td>
  </tr>
<%	if session("asiAllowed") or session("oasiAllowed") then %>
		<tr>
		  <td align="right"><a href="login_inventory.asp?task=logout" onMouseOver="gemL.src=gem_green.src" onMouseOut="gemL.src=gem_orange.src"><img src="../images/gem_orange.gif" width="17" height="20" name="gemL" border="0"></a>&nbsp;</td>
		  <td colspan="2"><a href="login_inventory.asp?task=logout" onMouseOver="gemL.src=gem_green.src" onMouseOut="gemL.src=gem_orange.src" class="linkMed"><%=info(18)%></a></font></td>
		</tr><%
	end if

	if session("resultsAccess") then %>
		<tr>
		  <td align="right"><a href="login_inventory.asp?task=logout" onMouseOver="gemLR.src=gem_green.src" onMouseOut="gemLR.src=gem_orange.src"><img src="../images/gem_orange.gif" width="17" height="20" name="gemLR" border="0"></a>&nbsp;</td>
		  <td colspan="2"><a href="login_inventory.asp?task=logout" onMouseOver="gemLR.src=gem_green.src" onMouseOut="gemLR.src=gem_orange.src" class="linkMed"><%=info(19)%></a></font></td>
</tr>		<%		
	end if
%></table></div>
<table class='tableStyle2m' border="0" cellpadding="2" cellspacing="0" width="680">
    
  <tr>
    <td align="left" class="fontMed" colspan="3" valign="top">&nbsp;</td>
  </tr>
  <tr>
	<td align="left" class="fontMed" colspan="2" valign="top"><a href="login_inventory.asp?passLevel=inventory"><img src="../images/logo_inventories.gif" border="0" width="100" height="100"></a></td>
	<td align="left" class="fontMed"><%=info(1)%><br>&nbsp;<br><%=info(2)%><br>&nbsp;</td>
  </tr>
  <tr>
	<td colspan="3" class="fontMed"><%=info(3)%><br>&nbsp;<br><%=info(4)%><br>&nbsp;<br><%=info(5)%><br>&nbsp;<br><%=info(7)%><br>&nbsp;<br><%=info(6)%>
	<!--<br>&nbsp;<br><b><%=info(7)%></b><br>
	<%=info(8)%>--></font>
	</td>
  </tr>
  <tr>
	<td align="left" colspan="3" class="fontMed">&nbsp;</td><!-- would you like to:-->
  </tr>


</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>
