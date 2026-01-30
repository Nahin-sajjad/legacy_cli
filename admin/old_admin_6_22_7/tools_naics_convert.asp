<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->
	
<%
'	+++++	Define page vars
	tableWidth = 600
	colSpan = 5
	
	pageTitle = "NAICS conversion database tool"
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
	Server.ScriptTimeOut = 7200
	
	Set rsDB = Server.CreateObject("ADODB.Recordset")	
	Set rsDB2 = Server.CreateObject("ADODB.Recordset")

	ID = Request.QueryString("ID")
	manual = Request.QueryString("manual")
	naicsCode = Request.QueryString("naicsCode")
	dataField = Request.Form("dataField")
	task = Request.QueryString("task")

	if task = "bulk" then
		sicCode = Request.Form("sicCode")
		naicsCode = Request.Form("naicsCode")
		if isNumeric(setCode) and isNumeric(naicsCode) then
			sicCode = int(sicCode)
			naicsCode = int(naicsCode)
			SQL = "UPDATE demog SET naicsCode = " & naicsCode & " WHERE employers_field=" & sicCode
			rsDB.open SQL,instConn,1,3
			set rsDB = Nothing
			set rsDB2 = Nothing
		end if
		Response.Redirect("tools_naics_convert.asp")
	end if
	
'	set new code using manually entered code #	
	if Request.QueryString("manual") then
		setCode = Request.Form("naicsCode")
		if isNumeric(setCode) then
			SQL = "UPDATE demog SET naicsCode = " & setCode & " WHERE ID=" & ID
			if setCode = 999999 then
				SQL = "UPDATE demog SET employers_field = 9999, naicsCode = " & setCode & ", employers_field_text = 'Unknown' WHERE ID=" & ID
			end if
			rsDB.open SQL,instConn,1,3
			set rsDB = Nothing
			set rsDB2 = Nothing
		end if
		Response.Redirect("tools_naics_convert.asp")
	end if
		
'	set new code using value from link		
	if naicsCode <> "" and isNumeric(naicsCode) then ' set a field
		naicsCode = int(naicsCode)
		SQL = "UPDATE demog SET naicsCode = " & naicsCode & " WHERE ID=" & ID
		if naicsCode = 999999 then
			SQL = "UPDATE demog SET employers_field = 9999, naicsCode = " & naicsCode & ", employers_field_text = 'Unknown' WHERE ID=" & ID
		end if
		rsDB.open SQL,instConn,1,3
		set rsDB = Nothing
		set rsDB2 = Nothing
		Response.Redirect("tools_naics_convert.asp")
	end if

'	find number of records and bad records
	badRecords = 0 
	SQL = "SELECT contact.ID, naicsCode, employers_field, employers_field_text FROM (contact LEFT JOIN demog ON contact.ID = demog.ID) WHERE naicsCode IS NULL AND (lblVersion='13R' OR lblVersion='13O')"
	rsDB.Open SQL, instConn, 1,3
	while not rsDB.EOF
		noText = false
		noCode = false
		noNaicsCount = noNaicsCount + 1
		sicText = rsDB("employers_field_text")
		sicCode = rsDB("employers_field")
		
		if isNull(sicText) or sicText = "" then noText = true
		if isNull(sicCode) or sicCode = "" then noCode = true
		
		if noText and noCode then
			badRecords = badRecords + 1
			SQL2 = "UPDATE demog SET employers_field=9999, naicsCode=999999, employers_field_text = 'Unknown' WHERE ID=" & rsDB("ID")
			rsDB2.Open SQL2,instConn,1,3
		end if
		
		rsDB.moveNext
	wend
	rsDB.Close
%>
<div align='center'><center>
<table class='tableStyle1a' width='<%=tableWidth%>' cellpadding='0' cellspacing='0'>
  <tr class='heading1'>
    <td width="<%=tableWidth%>"><img src='../images/spacer.gif' width="<%=tableWidth%>" height='1'></td>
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

	Response.Write("<tr><td colspan='" & colSpan & "'><font color='#009900'>" & noNaicsCount - badRecords & "</font> records can be converted.</td></tr>")

'	record to work on:		
	SQL = "SELECT contact.firstName, contact.lastName, contact.lblDate, contact.ID, demog.employers_field, demog.employers_field_text, demog.current_occupation_text FROM (contact LEFT JOIN demog ON contact.ID = demog.ID) WHERE ( demog.naicsCode IS NULL AND (lblVersion='13R' OR lblVersion='13O') ) ORDER BY contact.ID LIMIT 1"
	rsDB.Open SQL, instConn, 0,1
	if not rsDB.BOF And not rsDB.EOF then
		Response.Write("<div align='center'><center><table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
		Response.Write("<tr><td><u>Record ID#</td><td><u>Date</td><td><u>SIC code</td><td><u>SIC text</u></td><td><u>Occupation</u></td></tr>" & chr(10))

		sicText = rsDB("employers_field_text")
		if isNull(sicText) then sicText = ""
		
		sicCode = rsDB("employers_field")
		if isNull(sicCode) then sicCode = ""
		
		sicText = replace(sicText,"-"," ")
		sicText = replace(sicText,":"," ")
		sicText = replace(sicText,";"," ")
		sicText = replace(sicText,","," ")
		sicText = replace(sicText,"."," ")
		sicText = replace(sicText,"/"," ")
		sicText = replace(sicText,"   "," ")
		sicText = replace(sicText,"  "," ")
		sicText = replace(sicText,"'","")
		sicText = replace(sicText,chr(34),"")
				
		ID = rsDB("ID")
		lblDate = rsDB("lblDate")
		full_name = rsDB("firstName") & " " & rsDB("lastName")
		socText = rsDB("current_occupation_text")
		rsDB.close
		
		title = ""
		topicTitle = ""
		sicCodeTopic = 0
		searchText = dataField
		if dataField = "" then searchText = sicText
		
		if sicCode <> "" and len(sicCode) > 2 then
			sicCodeTopic = left(sicCode,len(sicCode)-2)' find SIC code topic
			sicCodeTopic = sicCodeTopic + "00"
			sicCodeTopic = cInt(sicCodeTopic)
			
			sicCode = cInt(sicCode)
			
			rsDB.Open "SELECT title FROM sic WHERE sicCode=" & sicCode,codesConn,0,1
			if not rsDB.EOF then
				title = rsDB("title")
				if dataField = "" then searchText = title
			end if
			rsDB.Close
			
			rsDB.Open "SELECT title FROM sic WHERE sicCode=" & sicCodeTopic,codesConn,0,1
			if not rsDB.EOF then topicTitle = rsDB("title")
			rsDB.Close
		end if
		
		Response.Write("<tr><td><a href='record_display.asp?ID=" & ID & "' class='linkMed'>" & ID & "<a></td>" & chr(10))
		Response.Write("<td>" & lblDate & "</td>" & chr(10))
		Response.Write("<td>" & sicCode & "</td>" & chr(10))
		Response.Write("<td>" & sicText & "</td>" & chr(10))
		Response.Write("<td>" & socText & "</td></tr>" & chr(10))
		if sicCode <> "" then Response.Write("<tr><td colspan='5'>SIC code " & sicCodeTopic & " is " & topicTitle & "<br>SIC code " & sicCode & " is " & title & "</td></tr>" & chr(10))
		Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br></td></tr></table></center></div>" & chr(10))
		allDone = false
		
		else
			rsDB.close
			Response.Write("<p align='center'>No records found!</p>")
			allDone = true
	end if
		
	Response.Write("<div align='center'><center><table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
	Response.Write("<form method='post' action='tools_naics_convert.asp?ID=" & ID & "&manual=true' class='linkMed'>" & chr(10))
	Response.Write("<tr><td><b>Options:<b></td></tr>")
		
	Response.Write("<tr><td>&nbsp;&nbsp;&nbsp;Set this record as <a href='tools_naics_convert.asp?naicsCode=999999&ID=" & ID & "' class='linkMed'>999999</a> (Unknown)")
	Response.Write("&nbsp;or as:&nbsp;<input type='text' name='naicsCode' size='5'>&nbsp;&nbsp;<input type='submit' class='submit' value='Set Code'>")
	Response.Write("<input type='hidden' name='employers_field_text'></form></td></tr>")
	Response.Write("<tr><form method='post' action='tools_naics_convert.asp?task2=lookUp' id=form2 name=form2>" & chr(10))
	Response.Write("<td>&nbsp;&nbsp;&nbsp;Search NAICS codes:&nbsp;<input type='text' name='dataField' size='25' value='" & searchText & "'>&nbsp;&nbsp;<input type='submit' class='submit' value='Search' name='submit2'>&nbsp;&nbsp;<img src='../images/nav_dot.gif'>&nbsp;<a href=""javascript:openPopupWindow('../instruments/lookup_naics.asp',400,640);"" class='linkMed'>NAICS lookup utility</a>&nbsp;-<a href=""javascript:openPopupWindow('../instruments/lookup_sic.asp',400,640);"" class='linkMed'>SIC</a></td></form></tr>" & chr(10))
	
'	Response.Write("<tr><form method='post' action='tools_naics_convert.asp?task=bulk' id=form3 name=form3>" & chr(10))	
'	Response.Write("<td><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;&nbsp;&nbsp;Convert SIC code <input type='text' size='6' name='sicCode'> to the NAICS code <input type='text' name='naicsCode' size='8'>&nbsp;&nbsp;<input type='submit' value='Bulk convert' name='submit3'></td></form></tr>" & chr(10))
	
	Response.Write("</table></center></div>" & chr(10))
	
	if not allDone then ' there are records to convert
		SQL = "SELECT naicsCode, title FROM naics WHERE title = '" & sicText & "'"
		rsDB2.Open SQL, codesConn,0,1
		if not rsDB2.BOF and not rsDB2.EOF then' exact match found
			naicsCode = rsDB2("naicsCode")
			SQL = "UPDATE demog SET naicsCode = " & naicsCode & " WHERE ID=" & ID
			rsDB.Open SQL,instConn,1,3
			Response.Write("<p align='center'>&nbsp;<br><font color='#006600'>Exact match found: " & sicText & " is NAICS code# " & naicsCode & "</font><br>Record ID# " & ID & " has been updated.</p>")
			Response.Write("<p align='center'>&nbsp;<br><img scr=../images/nav_dot.gif>&nbsp;<a href='tools_naics_convert.asp' class='linkMed'>Move on to the next record</a></p>")
			rsDB2.Close
			else' pick apart code text
				rsDB2.Close
				Response.Write("<div align='center'><center><table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
		
	'			List sic db search results			
				if Request.QueryString("task2") = "lookUp" then ' search database
					
					SQL = "SELECT naicsCode, title FROM naics WHERE title LIKE '%" & dataField & "%'"
					rsDB2.Open SQL, codesConn,0,1
					if not rsDB2.BOF and not rsDB2.EOF then
						Response.Write("<tr><td align='left'>&nbsp;<br><b>Matches to '" & dataField & "':</b></td></tr>" & chr(10))
						rsDB2.movefirst
						while not rsDB2.EOF
							naicsCode2 = rsDB2("naicsCode")
							sicText2 = rsDB2("title")
							Response.Write("<tr><td><a href='tools_naics_convert.asp?naicsCode=" & naicsCode2 & "&ID=" & ID & "' class='linkMed'>" & naicsCode2 & "</a>")
							Response.Write("&nbsp;" & sicText2 & "</td></tr>" & chr(10))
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
				for c = 1 to len(sicText)
					if mid(sicText,c,1) = " " then
						search(searchNum) = mid(sicText,startPos,(c-startPos))
						if right(search(searchNum),1) = "s" then search(searchNum) = left(search(searchNum),len(search(searchNum))-1)
						searchNum = searchNum + 1
						startPos = c + 1
					end if
				next
				search(searchNum) = right(sicText,(c - startPos))
				if right(search(searchNum),1) = "s" then search(searchNum) = left(search(searchNum),len(search(searchNum))-1)
		
	'			search for one employers field word also
				if not isNull(socText) then
					searchNum = searchNum + 1
					for c = 1 to len(socText)
						if mid(socText,c,1) = " " then
							search(searchNum) = left(socText,c-3)
							exit for
						end if
					next
					
					if search(searchNum) = "" then
						if len(socText) < 1 then socText = " "
						search(searchNum) = left(socText,len(socText)-1)
						else
						searchNum = searchNum - 1
					end if
				end if
					
				Response.Write("<tr><td>")
					
				if searchNum >= 3 then
					Response.Write("<br><font><b>" & search(1) & "," & search(2) & "," & search(3) & "</b><br>")
					SQL = "SELECT naicsCode, title FROM naics WHERE ( title LIKE '%" & search(1) & "%' AND title LIKE '%" & search(2) & "%' AND title LIKE '%" & search(3) & "%')"
					call findSQL(SQL)
							
					Response.Write("<br><font><b>" & search(2) & "," & search(3) & "</b><br>")
					SQL = "SELECT naicsCode, title FROM naics WHERE ( title LIKE '%" & search(2) & "%' AND title LIKE '%" & search(3) & "%')"
					call findSQL(SQL)
							
					Response.Write("<br><font><b>" & search(1) & "," & search(3) & "</b><br>")
					SQL = "SELECT naicsCode, title FROM naics WHERE ( title LIKE '%" & search(1) & "%' AND title LIKE '%" & search(3) & "%')"
					call findSQL(SQL)
				end if
					
				if searchNum >= 2 then
					Response.Write("<br><font><b>" & search(1) & "," & search(2) & "</b><br>")
					SQL = "SELECT naicsCode, title FROM naics WHERE ( title LIKE '%" & search(1) & "%' AND title LIKE '%" & search(2) & "%')"
					call findSQL(SQL)
				end if
					
				for c = 1 to searchNum
					Response.Write("<br><font><b>" & search(c) & "</b><br>")
					call findMatch(search(c))
				next
					
				Response.Write("</td></tr>")
				Response.Write("</table></center></div>" & chr(10))
		end if

	end if ' allDone
	Response.Write("<p align='center'>&nbsp;</p>")

%>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
<%
	function findSQL(SQL)
		rsDB2.Open SQL, codesConn,0,1
		if not rsDB2.BOF and not rsDB2.EOF then' matchs found
			rsDB2.movefirst
			while not rsDB2.EOF
				naicsCode = rsDB2("naicsCode")
				sicText = rsDB2("title")
				Response.Write("&nbsp;&nbsp;&nbsp;<a href='tools_naics_convert.asp?naicsCode=" & naicsCode & "&ID=" & ID & "' class='linkMed'>" & naicsCode & "</a>&nbsp;&nbsp; " & sicText & "<br>" )
				rsDB2.MoveNext
			wend
			else
				Response.Write( "&nbsp;&nbsp;&nbsp;No matches found<br>" )
		end if
		rsDB2.Close
	end function
								
	function findMatch(searchText)
		SQL = "SELECT naicsCode, title FROM naics WHERE title LIKE '%" & searchText & "%'"
		call findSQL(SQL)
	end function
			
%>
