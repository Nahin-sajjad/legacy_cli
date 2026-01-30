<!-- footer -->
<%
	noBack = true
	noHome = true
%>

<div align="center"><center>
<table border="0" cellspacing="0" cellpadding="0" width="792">
  <tr>
    <td align="center">&nbsp;<br><%
		if not noBack then %><a class='linkSmall' href="javascript:history.back()" onMouseOver="window.status='Go back a page.' ; return true" onMouseOut="window.status='Achieving Styles Institute'; return true"><img src="../images/button_back.gif" alt="Go back a page" border="0" width="55" height="30"></a>&nbsp;<%
			end if
		if not noHome then %>&nbsp;<a class='linkSmall' href="../index.asp" onMouseOver="window.status='Go to the CLI home page.' ; return true" onMouseOut="window.status='Achieving Styles Institute'; return true"><img src="../images/button_home.gif" alt="Go to the CLI home page" border="0" width="55" height="30"></a><%end if%></td>
  </tr>
  <tr class='fontSmall'>
	<td align="center"><hr style="color:#666666;" /></td>
  </tr>
<%
	if session("memberAccess") and session("accountType") = 2 then Response.Write("<tr class='fontSmall'><td align='center'>- <a href='../" & application("cartFolder") & "/account_admin.asp' class='linkSmall' target='_parent'>CLI Certified Associates' Resource Center</a> -</td></tr>" & chr(10)) 
	if session("passAccess") then Response.Write("<tr class='fontSmall'><td align='center'>- <a href='../admin/admin.asp' class='linkSmall'>CLI Admin Area</a> -</td></tr>" & chr(10)) 
%>
	<tr class='fontSmall'>
		<td align="center">&nbsp;</td>
	</tr>
	<tr class='fontSmall'>
		<td align="center">©&nbsp;<%=year(date())%> Jean Lipman-Blumen | All rights reserved</td>
	</tr>

</table>
</center></div>
<%
'diagnostic info, for diagnostic purposes only, should be disabled during normal production circumstances
acttype = session("accountType")
mgc = session("memberGroupCode")
mbrid = session("memberID")

diagnosticInfoText = "<span style='color:#cccccc;'>acttpe: " & acttype
diagnosticInfoText = diagnosticInfoText & "<br>mgc:" & mgc
diagnosticInfoText = diagnosticInfoText & "<br>mbrid:" & mbrid &"</span>"

'response.Write(diagnosticInfoText)

%>

<!--<img src='../images/spacer.gif' width='10' height='200'>-->

<!-- end footer -->