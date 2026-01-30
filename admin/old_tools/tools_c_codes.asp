
<!-- #include file="ssi/dbconn.asp"-->

<%
'	8/22/2002  ver 2.1
'	9/17/2002 Version 7.3
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	This tool was used 9/28/2004 to update the instruments.mdb demog.citizenship table to use
'	a new ISO 3166 country codes.

'	The codes.mdb database has been updated to contain both the original and new country code

	Response.Buffer = true
	if not session("webMasterAccess") then Response.Redirect("login.asp?task=logout")
	
	tableWidth = 600
	
	set rsDB = server.CreateObject("ADODB.Recordset")
	
%>

<html>
<head>

<title>ASI: Convert demog.citizenship country codes tool: 9/29/4</title>

<link rel="stylesheet" href="../../styles.css" type="text/css">

</head>

<body bgcolor="#FFFFFF" background="../images/background.gif">

<div align="center"><center>
<table width="600" cellspacing="0" cellpadding="0" border="0">
  <tr>
	<td align="center">&nbsp;<br><a href="../../index.asp"><img src="../images/banner_asi.gif" target="top" alt="Go to the ASI admin page" border="0" width="580" height="74"></a></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td width="300"><img src="../images/spacer.gif" width="300" height="1" border="0"></td>
	<td width="300"><img src="../images/spacer.gif" width="300" height="1" border="0"></td>
  </tr>


<%
	convertCodes = false
	if Request.QueryString("task") = "convert" then
		convertCodes = true
		Response.Write("  <tr><td colspan='2' class='fontHeading'>Countries codes being converted:<br><img src='images/div_grey.gif' width='" & tableWidth & "' height='1'></td></tr>" & chr(10))
	end if
	
	displayCodes = false
	if Request.QueryString("task") = "displayCodes" then
		displayCodes = true
		Response.Write("  <tr><td colspan='2' class='fontHeading'>Country codes db:<br><img src='images/div_grey.gif' width='" & tableWidth & "' height='1'></td></tr>" & chr(10))
	end if
%>

	<tr class="fontMed">
		<td colspan="2" align="right">
<%
	dim codes(999,1)
	server.ScriptTimeout = 1200' 10 minutes
	
	if convertCodes or displayCodes then
		codeCount = 0	
		codeSQL = "SELECT countries.countryCode, countries.oldCode, countries.country FROM countries WHERE oldCode IS NOT NULL ORDER BY oldCode"
		rsDB.Open codeSQL,codesConn,1,1
		if not rsDB.BOF and not rsDB.EOF then
			for c = 1 to 999
				if c = rsDB("oldCode") then ' add code
					codeCount = codeCount + 1
					codes(c,0) = rsDB("oldCode")
					codes(c,1) = rsDB("countryCode")
					if displayCodes then Response.Write("<br>" & rsDB("country") & " country code " & codes(c,0) & " will now be: " & codes(c,1) )
					rsDB.movenext
					else
						codes(c,0) = c
						codes(c,1) = 0	
						if displayCodes then Response.Write("<br>No country code " & codes(c,0) & " will now be: " & codes(c,1) )
				end if
			next
		end if
		rsDB.Close
	end if ' if convertCodes or displayCodes
	
	if convertCodes then
		for c = 0 to 4 ' do in stages
			SQL = "SELECT demog.ID, demog.citizenshipOriginal, demog.citizenship FROM demog WHERE (ID >= " & c*8000 & ") AND (ID < " & (c*8000) + 8000 & ") ORDER BY ID ASC"
			rsDB.Open SQL,instConn,1,3
			while not rsDB.EOF
				citizenshipOriginal = rsDB("citizenshipOriginal")
				if isNull(citizenshipOriginal) then
					Response.Write("<br>ID# " & rsDB("ID") & ": Old citizenship=Null is still Null")
					rsDB("citizenship") = Null ' leave as null
					rsDB.update
						else
						rsDB("citizenship") = codes(citizenshipOriginal,1) ' ,1 = new country code
						rsDB.update
						Response.Write("<br>ID# " & rsDB("ID") & ": Old citizenship=" & citizenshipOriginal & " is now " & codes(citizenshipOriginal,1))
				end if
				rsDB.MoveNext
			wend
			rsDB.close
			Response.flush
		next
	end if ' convertCodes
	
	set rsDB = nothing
	server.ScriptTimeout = 90' reset to default

%>
	<br>&nbsp;<br>&nbsp;</td>
  </tr>
  
	  <tr>
		<td height="26" colspan="2" class="fontHeading">Convert country codes tool: 9/29/4:<br><img src="../images/div_grey.gif" width="<%=tableWidth%>" height="1"><br>&nbsp;</td>
	  </tr>
	  <tr>
		<td height="26" colspan="2" class="fontMed"><a href="tools_c_codes.asp?task=displayCodes" class="linkMed">Display country codes in codes.mdb database</a></td>
	  </tr>
	  <tr>
		<td height="26" colspan="2" class="fontMed"><a href="tools_c_codes.asp?task=convert" class="linkMed">Convert country codes in main database</a></td>
	  </tr>
</table>
</center></div>

</body>
</html>