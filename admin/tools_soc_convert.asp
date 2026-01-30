<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<%
' ---- Open the instruments DB connection ----
Dim connInst
Set connInst = Server.CreateObject("ADODB.Connection")
connInst.Open instConn
%>
	
<%
'	+++++	Define page vars
	tableWidth = 600
	colSpan = 5

	pageTitle = "SOC conversion database tool"
	basePageTitle = "<a href='tools.asp' class='linkHeading'>Tools:</a>&nbsp;"
	
	pageIconHtml = "<img src='../images/system/icon_system_tools.gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<%

	task = Request.QueryString("task")

	Set rsDB = Server.CreateObject("ADODB.Recordset")
	Set rsDB2 = Server.CreateObject("ADODB.Recordset")

	ID = Request.QueryString("ID")
	manual = Request.QueryString("manual")
		
'	set new code using manually entered code #	
	if Request.QueryString("manual") then
		setCode = Request.Form("current_occupation")
		if isNumeric(setCode) then
			SQL = "UPDATE instruments.demog SET current_occupation = " & setCode & " WHERE ID=" & ID
			if setCode = 9999 then
				SQL = "UPDATE instruments.demog SET current_occupation = " & setCode & ", current_occupation_text = 'Unknown' WHERE ID=" & ID
			end if
			connInst.Execute(SQL)
		end if
		Response.Redirect("tools_soc_convert.asp")
	end if
		
'	set new code using value from link		
	socCode = Request.QueryString("socCode")
	if socCode <> "" and isNumeric(socCode) then ' set a field
		SQL = "UPDATE instruments.demog SET current_occupation = " & socCode & " WHERE ID=" & ID
		if socCode = 9999 then
			SQL = "UPDATE instruments.demog SET current_occupation = " & socCode & ", current_occupation_text = 'Unknown' WHERE ID=" & ID
		end if
		connInst.Execute(SQL)
		Response.Redirect("tools_soc_convert.asp")
	end if

'	find empty records and bad records
	Set rsDB2 = Server.CreateObject("ADODB.Recordset")
	noSocCode = 0
	SQL = "SELECT ID, current_occupation, current_occupation_text FROM instruments.demog WHERE current_occupation IS NULL ORDER BY ID"
	rsDB.Open SQL, connInst, 1,3
	while not rsDB.EOF
		noSocCode = noSocCode + 1
		socText = rsDB("current_occupation_text")
	
		if isNull(socText) or socText = "" or socText = " " then
			badRecords = badRecords + 1
			SQL2 = "UPDATE instruments.demog SET current_occupation=9999, current_occupation_text = 'Unknown' WHERE ID=" & rsDB("ID")
			connInst.Execute(SQL2)
		end if
		
		rsDB.moveNext
	wend
	rsDB.Close
%>
<div align='center'><center>
<table class='tableStyle1a' width='<%=tableWidth%>' cellpadding='0' cellspacing='0'>
  <tr class='heading1'>
    <td colSpan='<%=colSpan%>' width="<%=tableWidth%>"><img src='../images/spacer.gif' width="<%=tableWidth%>" height='1'></td>
  </tr>
  <tr class='heading1'>
    <td align='left' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
<%

	Response.Write("<tr><td colspan='" & colSpan & "'>There are <font color='#009900'>" & noSocCode - badRecords & "</font> records that can be converted.<br>&nbsp;</td></tr>")

'	record to work on:		
	SQL = "SELECT contact.firstName, contact.lastName, contact.lblDate, contact.ID, demog.current_occupation, demog.current_occupation_text, demog.employers_field_text FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) WHERE ( demog.current_occupation IS NULL ) ORDER BY contact.ID"
	rsDB.Open SQL, connInst, 1, 3 ' 
	if not rsDB.BOF And not rsDB.EOF then
		Response.Write("<div align='center'><center><table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
		Response.Write("<tr><td><u>Record ID#</td><td><u>Date</td><td><u>SOC code</td><td><u>SOC text</u></td><td><u>Employer field</u></td></tr>" & chr(10))
		
		socText = rsDB("current_occupation_text")

		socText = replace(socText,"-"," ")
		socText = replace(socText,":"," ")
		socText = replace(socText,";"," ")
		socText = replace(socText,","," ")
		socText = replace(socText,"."," ")
		socText = replace(socText,"/"," ")
		socText = replace(socText,"   "," ")
		socText = replace(socText,"  "," ")
		socText = replace(socText,"'","")
		socText = replace(socText,chr(34),"")
			
		ID = rsDB("ID")
		lblDate = rsDB("lblDate")
		full_name = rsDB("firstName") & " " & rsDB("lastName")
		socCode = rsDB("current_occupation")
		fieldText = rsDB("employers_field_text")

		Response.Write("<tr><td><a href='record_display.asp?ID=" & ID & "' class='linkMed'>" & ID & "<a></td>" & chr(10))
		Response.Write("<td>" & lblDate & "</td>" & chr(10))
		Response.Write("<td>" & socCode & "</td>" & chr(10))
		Response.Write("<td>" & socText & "</td>" & chr(10))
		Response.Write("<td>" & fieldText & "</td></tr>" & chr(10))
		Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br></td></tr></table></center></div>" & chr(10))
		else
			Response.Write("<p align='center'>No records found!</p>")
	end if
	rsDB.close	
	Response.Write("<div align='center'><center><table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
	Response.Write("<form method='post' action='tools_soc_convert.asp?ID=" & ID & "&manual=true'>" & chr(10))
	Response.Write("<tr><td class='fontLarge'>Options:</td></tr>")
		
	Response.Write("<tr><td>&nbsp;&nbsp;&nbsp;Set this record as <a href='tools_soc_convert.asp?socCode=9999&ID=" & ID & "' class='linkMed'>9999</a> (Unknown)")
	Response.Write("&nbsp;or as:&nbsp;<input type='text' name='current_occupation' size='5'>&nbsp;&nbsp;<input type='submit' class='submit' value='Set Code' id='submit'1 name='submit'1>")
	Response.Write("<input type='hidden' name='current_occupation_text'></form></td></tr>")
	Response.Write("<tr><form method='post' action='tools_soc_convert.asp?task2=lookUp' id=form2 name=form2>" & chr(10))
		
	Response.Write("<td>&nbsp;&nbsp;&nbsp;Search the SOC codes for:&nbsp;<input type='text' name='dataField' size='15'>&nbsp;&nbsp;<input type='submit'class='submit' value='Search' name='submit2'>&nbsp;&nbsp;&nbsp;&nbsp;<img src='../images/nav_dot.gif'>&nbsp;<a href=""javascript:openPopupWindow('../instruments/lookup_soc.asp',400,640);"" class='linkMed'>SOC lookup utility</a></td></form></tr>" & chr(10))
	Response.Write("</table></center></div>" & chr(10))
		
	Set rsDB2 = Server.CreateObject("ADODB.Recordset")
	SQL = "SELECT socCode, occupation FROM codes.soc WHERE occupation = '" & socText & "'"
	rsDB2.Open SQL, codesConn
	if not rsDB2.BOF and not rsDB2.EOF then' exact match found
		socCode = rsDB2("socCode")
		SQL = "UPDATE instruments.demog SET current_occupation = " & socCode & " WHERE ID=" & ID
		connInst.Execute(SQL)
		Response.Write("<p align='center'>&nbsp;<br><font color='006600'>Exact match found: " & socText & " is SOC code# " & socCode & "</font><br>Record ID# " & ID & " has been updated.</p>")
		rsDB2.Close
		else' pick apart code text
			rsDB2.Close
			Response.Write("<div align='center'><center><table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
	
'			List SOC db search results			
			if Request.QueryString("task2") = "lookUp" then ' search SOC database
				dataField = Request.Form("dataField")

				SQL = "SELECT socCode, occupation FROM codes.soc WHERE occupation LIKE '%" & dataField & "%'"
				rsDB2.Open SQL, codesConn,0,1
				if not rsDB2.BOF and not rsDB2.EOF then
					Response.Write("<tr><td align='left'>&nbsp;<br><b>Matches to '" & dataField & "':</b></td></tr>" & chr(10))
					rsDB2.movefirst
					while not rsDB2.EOF
						socCode2 = rsDB2("socCode")
						socText2 = rsDB2("occupation")
						Response.Write("<tr><td><a href='tools_soc_convert.asp?socCode=" & socCode2 & "&ID=" & ID & "' class='linkMed'>" & socCode2 & "</a>")
						Response.Write("&nbsp;" & socText2 & "</td></tr>" & chr(10))
						rsDB2.MoveNext
					wend
					else
						Response.Write("<tr><td>&nbsp;<br><b>No matches were found</b> - Try using partial words also.</td></tr>" )
				end if
				Response.Write("<tr><td>&nbsp;</td></tr>" & chr(10))
				rsDB2.Close
			end if' task2 = lookUp

			Response.Write("<tr><td><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br></td></tr>")
	
			dim search(10)
			searchNum = 1
			startPos = 1
			for c = 1 to len(socText)
				if mid(socText,c,1) = " " then
					search(searchNum) = mid(socText,startPos,(c-startPos))
					if right(search(searchNum),1) = "s" then search(searchNum) = left(search(searchNum),len(search(searchNum))-1)
					
					searchNum = searchNum + 1
					startPos = c + 1
				end if
			next
			search(searchNum) = right(socText,(c - startPos))
	
'			search for one employers field word also
			if not isNull(fieldText) then
				searchNum = searchNum + 1
				for c = 1 to len(fieldText)
					if mid(fieldText,c,1) = " " then
						search(searchNum) = left(fieldText,c-3)
						if right(search(searchNum),1) = "s" then search(searchNum) = left(search(searchNum),len(search(searchNum))-1)
					
						exit for
					end if
				next
				
				if search(searchNum) = "" and len(fieldText) > 0 then
					search(searchNum) = left(fieldText,len(fieldText)-1)
					else
					searchNum = searchNum - 1
				end if
			end if
				
			Response.Write("<tr><td>")
				
			if searchNum >= 3 then
				Response.Write("<br><font><b>" & search(1) & "," & search(2) & "," & search(3) & "</b><br>")
				SQL = "SELECT socCode, occupation FROM codes.soc WHERE ( occupation LIKE '%" & search(1) & "%' AND occupation LIKE '%" & search(2) & "%' AND occupation LIKE '%" & search(3) & "%')"
				call findSQL(SQL)
						
				Response.Write("<br><font><b>" & search(2) & "," & search(3) & "</b><br>")
				SQL = "SELECT socCode, occupation FROM codes.soc WHERE ( occupation LIKE '%" & search(2) & "%' AND occupation LIKE '%" & search(3) & "%')"
				call findSQL(SQL)
						
				Response.Write("<br><font><b>" & search(1) & "," & search(3) & "</b><br>")
				SQL = "SELECT socCode, occupation FROM codes.soc WHERE ( occupation LIKE '%" & search(1) & "%' AND occupation LIKE '%" & search(3) & "%')"
				call findSQL(SQL)
			end if
				
			if searchNum >= 2 then
				Response.Write("<br><font><b>" & search(1) & "," & search(2) & "</b><br>")
				SQL = "SELECT socCode, occupation FROM codes.soc WHERE ( occupation LIKE '%" & search(1) & "%' AND occupation LIKE '%" & search(2) & "%')"
				call findSQL(SQL)
			end if
				
			for c = 1 to searchNum
				Response.Write("<br><font><b>" & search(c) & "</b><br>")
				call findMatch(search(c))
			next
				
			Response.Write("</td></tr>")
			Response.Write("</table></center></div>" & chr(10))
	end if

	Response.Write("<p align='center'>&nbsp;</p>")

%>
<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='600'>
  <tr>
	<td><a href="tools_soc_convert.asp?task="></a></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
<%
	function findSQL(SQL)
		rsDB2.Open SQL, codesConn
		if not rsDB2.BOF and not rsDB2.EOF then' matchs found
			rsDB2.movefirst
			while not rsDB2.EOF
				socCode = rsDB2("socCode")
				socText = rsDB2("occupation")
				Response.Write("&nbsp;&nbsp;&nbsp;<a href='tools_soc_convert.asp?socCode=" & socCode & "&ID=" & ID & "' class='linkMed'>" & socCode & "</a>&nbsp;&nbsp; " & socText & "<br>" )
				rsDB2.MoveNext
			wend
			else
				Response.Write( "&nbsp;&nbsp;&nbsp;No matches found<br>" )
		end if
		rsDB2.Close
	end function
								
	function findMatch(searchText)
		SQL = "SELECT socCode, occupation FROM codes.soc WHERE occupation LIKE '%" & searchText & "%'"
		call findSQL(SQL)
	end function

	If Not connInst Is Nothing Then connInst.Close : Set connInst = Nothing
%>
