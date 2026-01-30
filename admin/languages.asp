<%

Response.Buffer = true

textCount = 1
dim languageText()
redim languageText(textCount)
if session("translatorAccess") then 'allow language consultants access to page, specitfy unique text blocks for them
	languageText(1) = ", Assigned Language: " & session("translatorLanguage")
 else 'user is logged in as admin, specify unique text blocks for them
	languageText(1) = ", Administrator Access"
	if not session("passAccess") then Response.Redirect("/admin/login.asp?task=logout") 'user is neither translator nor admin, execute logout
end if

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
	tableWidth = 800
	colSpan = 3
	
	pageTitle = "Language Management"
	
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

<body>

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
  <tr>
    <td align="left" height="26">Translator: <%=session("adminFullName")%><%=languageText(1)%></td>
    <td align="right"></td>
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

Set rs_pages= Server.CreateObject("ADODB.Recordset")
Set rs_language= Server.CreateObject("ADODB.Recordset")

strSQL1 = "SELECT * FROM pages ORDER BY description"
if session("passAccess") then 'admins should be able to see all languages
	strSQL2 = "SELECT description,lang_id FROM languages ORDER BY description"
else 'the translator should only see the language that is assigned to him/her
	strSQL2 = "SELECT description,lang_id FROM languages WHERE lang_id = " & session("translatorLanguageID") & " ORDER BY description"
end if
strSQL3 = "SELECT count(1) as strCount FROM languages"

rs_language.Open strSQL3, languageConn 'get total records
strCount = rs_language("strCount") 'save total records
rs_language.Close


%>
<table style="width:100%; " align="center">
<%
    Response.Write ("<tr>")
    Response.Write ("<th align='left'>")
    Response.Write ("Page")
    Response.Write ("</th>")
    Response.Write ("<th align='left'>")
    Response.Write ("Edit")
    Response.Write ("</th>")
    Response.Write ("</tr>")
	
	rs_pages.Open strSQL1, languageConn

	Do While not rs_pages.EOF
		Response.Write ("<tr>")
		Response.Write ("<td align='left' style='border-bottom:1px solid #efefef;'>")
		Response.Write(rs_pages("description"))
		Response.Write "<br><span style='font-size:12px; font-style:italic; color:#666;'>" &(rs_pages("url")) & "</span>"
		Response.Write ("</td>")
		Response.Write ("<td align='left' style='border-bottom:1px solid #efefef;'>")
		
		rs_language.Open strSQL2, languageConn
		recCount = 0
		Do While not rs_language.EOF
			dim description
			description = rs_language("description")
			Response.Write "<a href='language_edit.asp?language=" & description & "&page_id="&rs_pages("page_id")&"' class='linkLarge'>" & description & "</a>"
			recCount = recCount + 1 'inc record count
			if session("passAccess") then 'formatting for admins: add spacing line | to languages
				if recCount < strCount then Response.Write " | "
			end if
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
%>
</table>
</div>

</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
