<!-- footer -->

<div align="center"><center>
<table border="0" cellspacing="0" cellpadding="0" width="600"><!--
	<tr class='fontSmall'>
		<td align="center"><img src="images/spacer_h1.gif" width="446" height="2"></td>
	</tr>-->
	<tr class='fontSmall'>
	<td align="center"><a class='linkSmall' href="asi/asiinfo.asp">About the CLI</a>&nbsp;&nbsp;-&nbsp;&nbsp;<a class='linkSmall' href="leadership/books.asp">The Connective Edge</a>&nbsp;&nbsp;-&nbsp;&nbsp;<a
		href="asi/connective_leadership.asp" class='linkSmall'>Connective Leadership Model</a>&nbsp;&nbsp;-&nbsp;&nbsp;<a
		href="instruments/info.asp" class='linkSmall'>Use an Inventory</a><br>
		<a href="asi/contact_us.asp" class='linkSmall'>Contact the CLI</a>&nbsp;&nbsp;-&nbsp;&nbsp;<a class='linkSmall' href="index.asp">CLI
		Home Page</a>&nbsp;&nbsp;-&nbsp;&nbsp;<a class='linkSmall' href="articles/index_articles.asp">Articles</a>&nbsp;&nbsp;-&nbsp;&nbsp;<a
		href="asi/people.asp" class='linkSmall'>CLI Team</a>&nbsp;&nbsp;-&nbsp;&nbsp;<a class='linkSmall' href="asi/asiseminars.asp">Seminars</a>&nbsp;&nbsp;-&nbsp;&nbsp;<a class='linkSmall' href="instruments/faq_asi.asp">FAQ's</a></font><br>
		</td>
  </tr>
<%
	if session("memberAccess") and session("accountType") = 2 then Response.Write("<tr class='fontSmall'><td align='center'>- <a href='" & application("cartFolder") & "/account_admin.asp' class='linkSmall'>CLI Certified Practitioners' Resource Center</a> -</td></tr>" & chr(10)) 
	if session("passAccess") then Response.Write("<tr class='fontSmall'><td align='center'>- <a href='admin/admin.asp' class='linkSmall'>CLI Admin Area</a> -</td></tr>" & chr(10)) 
%>
	<tr class='fontSmall'>
		<td align="center">&nbsp;</td>
	</tr>
	<tr class='fontSmall'>
		<td align="center">©&nbsp;<%=year(date())%> Jean Lipman-Blumen | All rights reserved</td>
	</tr>
</table>
</center></div>

<!-- end footer -->