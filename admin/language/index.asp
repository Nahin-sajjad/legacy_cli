<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 2.0  5/10/2006

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("/admin/login.asp?task=logout")
codePage = 65001
response.charset = "utf-8"
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	msgCode = Request.QueryString("msgCode")
	
'	+++++	Define page vars
	frameName = "settings"
	tableWidth = 700
	colSpan = 3
	
	pageTitle = "Administrative Area Language Management"
	
	pageIconHtml = "<img src='/images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="/styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 60px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 40px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 100px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background="/images/background.gif" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="tableStyle1a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr class="heading1">
	<td width="<%=tableWidth-20%>"><!--<img src="/images/spacer.gif" width="<%=tableWidth-20%>" height="1">--></td>
	<td width="20"><img src="/images/spacer.gif" width="20" height="1"></td>
  </tr>
  <tr class="heading1">
    <td align="left" height="26"><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div class="tableStyle1a"  style="margin:0 auto;width:<%=tableWidth%>">
<%
'Dim adoCon			'Holds the Database Connection Object
Dim rsevent10		'Holds the recordset for the records in the database
Dim strSQL1			'Holds the SQL query to query the database
Dim strSQL2			'Holds the SQL query to query the database
Dim strCount		'Holds the Recordset Count
Dim recCount		'Holds the Current Counter

'Set adoCon = Server.CreateObject("ADODB.Connection")

'adoCon.Open "DRIVER={Microsoft Access Driver (*.mdb)}; DBQ=D:\inetpub\ConnectiveLeadership\_private\language.mdb"
'languagePath = Server.MapPath("/_private/language.mdb")
'languageConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & languagePath & ";"

Set rs_pages= Server.CreateObject("ADODB.Recordset")
Set rs_language= Server.CreateObject("ADODB.Recordset")

strSQL1 = "SELECT * FROM pages ORDER BY description"
strSQL2 = "SELECT description,sort_order FROM languages ORDER BY sort_order"
strSQL3 = "SELECT count(1) as strCount FROM languages"

'rs_language.Open strSQL3, adoCon 'get total records
rs_language.Open strSQL3, languageConn 'get total records
strCount = rs_language("strCount") 'save total records
rs_language.Close

%>
<table style="width:100%; " align="center">
<%
    Response.Write ("<tr>")
    Response.Write ("<th align='left'>")
    Response.Write ("Page Description")
    Response.Write ("</th>")
    Response.Write ("<th>")
    Response.Write ("Edit Language")
    Response.Write ("</th>")
    Response.Write ("</tr>")
	
'	rs_pages.Open strSQL1, adoCon
	rs_pages.Open strSQL1, languageConn

	Do While not rs_pages.EOF
		Response.Write ("<tr>")
		Response.Write ("<td align='left' style='border-bottom:1px solid #efefef;'>")
		Response.Write(rs_pages("description"))
		Response.Write "<br><span style='font-size:12px; font-style:italic; color:#666;'>" &(rs_pages("url")) & "</span>"
		Response.Write ("</td>")
		Response.Write ("<td align='center' style='border-bottom:1px solid #efefef;'>")
		
'		rs_language.Open strSQL2, adoCon
		rs_language.Open strSQL2, languageConn
		recCount = 0
		Do While not rs_language.EOF
			Response.Write rs_language("description")
			recCount = recCount + 1 'inc record count
			if recCount < strCount then Response.Write " | "
			rs_language.MoveNext
		Loop
		rs_language.Close
			
		Response.Write ("</td>")
		Response.Write ("</tr>")
		
		rs_pages.MoveNext
	Loop

	Set rs_language = Nothing

	rs_pages.Close
	Set rs_pages = Nothing
'	Set adoCon = Nothing
%>
</table>
</div>

</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
