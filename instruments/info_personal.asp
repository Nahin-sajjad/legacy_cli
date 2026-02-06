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
	
	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language")
	imgClose = ".gif' border='0'>"
	
	textCount = 8
	dim info_personal()
	redim info_personal(textCount)
	if session("language") = "usa" then
		info_personal(1) = "The results for each inventory (<a href='instrument.asp?lblVersion=13R&amp;groupCode=9999' class='linkMed'>ASI</a>, <a href='instrument.asp?lblVersion=13O&amp;groupCode=9999' class='linkMed'>OASI</a>) are presented as a polar graph with narrative feedback that describes the individual's <a href='../asi/connective_leadership.asp' class='linkMed'>Connective Leadership Profile</a>."
		info_personal(2) = "The narrative feedback details the behavioral styles that the individual calls upon most frequently, as well as those that the individual tends to ignore."
		info_personal(3) = "The narrative feedback also describes the strengths and drawbacks of the frequently used styles, as well as the benefits that the individual foregoes by failing to use the remaining styles."
		info_personal(4) = ""'"The <a href='instrument.asp?lblVersion=13R&amp;groupCode=9999' class='linkMed'>ASI</a> and <a href='instrument.asp?lblVersion=13O&amp;groupCode=9999' class='linkMed'>OASI</a> may be taken online. <b>Each inventory costs $75.00</b> (U.S.) and the results are available immediately online.  You may view or take the inventory and submit it without charge; however, if you wish to receive your results, you may pay using our secure credit card server or by sending a check or money order to:<br>The " & Application("companyName") & "<br>" & Application("companyAddress") & "<br>" & Application("cityStateZip")
		info_personal(5) = "Choose the inventory you would like to use:"
		info_personal(6) = "Take the ASI"
		info_personal(7) = "Take the OASI"
		info_personal(8) = "Take the ASSET"

		else
			for c = 1 to textCount
				info_personal(c) = imgOpen & "/info_personal_" & c & imgClose
			next
	end if ' session("language") = "usa"
			
%>

<html>

<head><!-- 4/24/3 : ver 8.0 : K.M.S -->
<title>ASI - Personal ASI inventory for evaluating leadership skills</title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner.asp'-->

<!--<p align='center'>session("language")=<%=session("language")%></p>-->

<div align="center"><center>
<table class='tableStyle2m' border="0" cellpadding="0" cellspacing="0" width="600">
  <tr>
    <td align="middle" colspan="2" class="fontMed"><p align="left"><b><%=info_personal(1)%></b><br>&nbsp;</td>
  </tr>
  <tr>
    <td><p align="left"><img src="../images/polargraph.gif" border="0" WIDTH="300" HEIGHT="250">&nbsp;</td>
    <td valign="top" class="fontMed"><p align="left"><%=info_personal(2)%></p>
    <p align="left"><%=info_personal(3)%><br>&nbsp;</td>
  </tr>
  <tr>
    <td colspan="2" class="fontMed"><p align="left"><%=info_personal(4)%><br></p>
    <p><b><%=info_personal(5)%><b><br>&nbsp; </font></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="580">
  <tr>
    <td width="290" align="middle" class="fontMed"><a href="instrument.asp?lblVersion=13R&amp;groupCode=9999" class="linkMed"><img src="../images/lbl_asi.gif" alt="Take the ASI" border="0" WIDTH="160" HEIGHT="110"><br><img src="images/nav_dot.gif" border="0" WIDTH="10" HEIGHT="18">&nbsp;<%=info_personal(6)%>&nbsp;<img src="images/nav_dot.gif" border="0" WIDTH="10" HEIGHT="18"></a></td>
    <td width="290" align="middle" class="fontMed"><a href="instrument.asp?lblVersion=13O&amp;groupCode=9999" class="linkMed"><img src="../images/lbl_oasi.gif" alt="Take the OASI" border="0" WIDTH="160" HEIGHT="110"><br><img src="images/nav_dot.gif" border="0" WIDTH="10" HEIGHT="18">&nbsp;<%=info_personal(7)%>&nbsp;<img src="images/nav_dot.gif" border="0" WIDTH="10" HEIGHT="18"></a></td>
  </tr>
</table>
</center></div>

<p>&nbsp;</p>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>
