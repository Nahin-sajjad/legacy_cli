<%
'	9/20/2006 Version 3.0
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	Convert demog.citizenship country codes Tool modified
'	Used on 9/20/2006 to update the instruments.mdb userInfo.country field
	
	Response.Buffer = true
	if not session("webMasterAccess") then Response.Redirect("login.asp?task=logout")
	
%>

<!--#include virtual='/ssi/dbconn.asp'-->
	
<%
'	+++++	Define page vars
	tableWidth = 600
	colSpan = 1
	frameName = "tools"
	
	pageTitle = "Convert userInfo.country country codes tool: 9/20/2006"
	basePageTitle = "<a href='tools.asp' class='linkHeading'>Tools:</a>&nbsp;"
	
	set rsDB = server.CreateObject("ADODB.Recordset")

'	Load countries array
	dim countries(999)
	for c = 0 to 999
		countries(c) = ""
	next
	
	rsDB.Open "SELECT countries.country, countries.countryCode FROM countries",codesConn,1,1
	while not rsDB.EOF
		countries(rsDB("countryCode")) = rsDB("country")
		rsDB.MoveNext
	wend
	rsDB.Close
		
	pageIconHtml = "<img src='../images/system/icon_system_tools.gif' width='18' height='18' border='0'>"

%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle1a' width='<%=tableWidth%>' cellpadding='0' cellspacing='0'>
  <tr class='heading1'>
	<td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td align='left' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='heading2'>
    <td width="200"><img src='../images/spacer.gif' width="200" height="1"></td><!--  -->
    <td width='<%=tableWidth-200%>'><img src='../images/spacer.gif' width='<%=tableWidth-200%>' height='1'></td>
  </tr>


<%
	displayCodes = true
	convertCodes = false
	
	if Request.QueryString("task") = "convert" then
		convertCodes = true
	end if
	
	server.ScriptTimeout = 1200' 10 minutes
	
	if convertCodes or displayCodes then
		codeCount = 0
		codeCountUsable = 0
		codeCountConverted = 0
		codeSQL = "SELECT userInfo.ID, userInfo.address, userInfo.country, userInfo.countryCode FROM userInfo WHERE country IS NOT NULL AND countryCode IS NULL and country <> 'usa'" & " LIMIT 500" 
	'	codeSQL = "SELECT userInfo.ID, userInfo.address, userInfo.country FROM userInfo WHERE country IS NOT NULL"
	'	Response.Write("  <tr><td colspan='2'>codeSQL=" & codeSQL & "</td></tr>")
		rsDB.Open codeSQL,instConn,1,3
		
		if not rsDB.BOF and not rsDB.EOF then ' records found 
			Response.Write("  <tr><td colspan='2' class='fontHeading'>Records with convertable names:<br><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
	'		codeCount = rsDB.RecordCount
			while not rsDB.EOF
				codeCount = codeCount + 1
				countryCode = -1
				for c = 0 to 999
					if cStr(countries(c)) = cStr(rsDB("country")) then
						countryCode = c
						codeCountUsable = codeCountUsable + 1
						exit for
					end if
				next
				
				
				Response.Write("  <tr>" & chr(10))
				Response.Write("	<td>" & rsDB("ID") & ": " & rsDB("address") & "</td>" & chr(10))
				Response.Write("	<td>" & rsDB("country") & "> " & countryCode & "</td>" & chr(10))
			'	Response.Write("  <tr><td>" & tableWidth & "</td></tr>" & chr(10))
				Response.Write("</tr>" & chr(10))
	
				if convertCodes and countryCode > -1 then
					rsDB("countryCode") = countryCode
					rsDB.update
					codeCountConverted = codeCountConverted + 1
				end if
					
				rsDB.MoveNext
			wend
			
			Response.Write("  <tr><td colspan='2'>" & codeCount & " records with country names found<br>&nbsp;</td></tr>" & chr(10))
		
			Response.Write("  <tr><td colspan='2'>" & codeCountUsable & " records can be converted<br>&nbsp;</td></tr>" & chr(10))
			
			if convertCodes then
				Response.Write("  <tr><td colspan='2'>" & codeCountConverted & " records have been converted successfully<br>&nbsp;</td></tr>" & chr(10))
			end if
				
			else ' no records
				Response.Write("  <tr><td colspan='2' class='fontHeading'>No records with convertable names found<br>&nbsp;</td></tr>" & chr(10))
		end if
		rsDB.Close
	end if ' if convertCodes or displayCodes
		
	set rsDB = nothing
	server.ScriptTimeout = 90' reset to default

%>
	<br>&nbsp;<br>&nbsp;</td>
  </tr>
	  <tr>
		<td height="26" colspan="2"><a href="tools_db_country.asp?task=convert" class="linkMed">Convert country codes in instruments database userInfo.country field</a></td>
	  </tr>
</table>
</center></div>

</body>
</html>