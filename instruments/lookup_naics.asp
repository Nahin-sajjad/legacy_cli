<!--#include virtual='/ssi/dbconn.asp'-->

<%
'	version 8.0 5/14/2004
'	8/16/2003 - code added to display gov only codes or all but gov codes : use style sheet

	Response.Buffer = true

	task = Request.QueryString("task")
	dataField = Request.Form("naicsCode")
	govWorker = Request.QueryString("govWorker")
	
	if govWorker <> "" then ' first time thru lookup utility
		session("showGovOnly") = false
		if govWorker = "true" then session("showGovOnly") = true
	end if
	
	Set cnDB2 = Server.CreateObject("ADODB.Connection")' codes.mdb connection
'	cnDB2.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & codesPath & ";"
	cnDB2.Open codesConn
	Set rsDB2 = Server.CreateObject("ADODB.Recordset")
		
%>

<html>

<head>
<title>ASI - NAICS lookup utility</title>
<script language="JavaScript">
<!--
	function setCode(naicsCode,naicsText) {// set form field in admin/inventory_edit.asp or instruments/section3.asp
	<%if session("passAccess") then ' don't use confirm window if an admin is logged in
		response.write("{")
		else
			response.write("if (confirm('This will set the NAICS code to ' + naicsText + ' (' + naicsCode + ')')) {")
	end if %>
			opener.document.editForm.naicsCode.value = naicsCode;
			if ( opener.document.editForm.employers_field_text.value == '' ) {
				opener.document.editForm.employers_field_text.value = naicsText;
				} else {
					if (confirm('Should the text you entered for employers field or business be updated?')) {
						opener.document.editForm.employers_field_text.value = naicsText;}
						}
			
			if ( naicsCode == 336410 && opener.document.editForm.employer_type[0].checked == true ) { 
				alert("Your answer to the question 'If employed, type of employer' will be changed to 'Large corporation'.  Please do not change this answer back.");
				opener.document.editForm.employer_type[0].checked = false;
				opener.document.editForm.employer_type[2].checked = true;
				}
			
			window.close();
			}
		}
	
	function naicsClose() {
//		window.open('http://assess.connectiveleadership.com/index.asp','index','toolbar,location,status,menubar,scrollbars,resizeable,width=640,height=400')
		opener.window.focus();window.close();
		}
	
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif" onLoad="document.forms[0].naicsCode.focus();document.forms[0].naicsCode.select()">

<form method="post" action="lookup_naics.asp?task=lookUp">

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="580">
  <tr>
	<td colspan="2" align="center"><a href="javascript:naicsClose()"><img src="../images/banner_asi.gif" alt="Go to the CLI home page" border="0" width="580" height="74"></a></td>
  </tr>
  <tr>
	<td colspan="2" class="fontHeading">NAICS code lookup utility</font></td>
  </tr>
  <tr>
	<td colspan="2"><hr></td>
  </tr>
  <tr>
	<td><font class="fontLarge">Search for:&nbsp;</font><input type="text" name="naicsCode" size="20" value="<%=dataField%>">&nbsp;<img src="images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="javascript:document.forms[0].submit();" class="linkMed">Search</a></td>
	<td align="right"><img src="images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="lookup_naics.asp?task=lookUp" class="linkMed">List all NAICS codes</a>&nbsp;&nbsp;</font></td>
  </tr>
  <tr>
	<td colspan="2"><hr></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="580">

<%
	if task = "lookUp" then' look for text string
'		SQL = "SELECT naicsCode, title FROM naics WHERE title LIKE '%" & dataField & "%'"
		SQL = "SELECT naicsCode, title FROM codes.naics WHERE title LIKE '%" & dataField & "%' AND naicsCode < 920000"
		if session("showGovOnly") then SQL = "SELECT naicsCode, title FROM codes.naics WHERE title LIKE '%" & dataField & "%' AND ( naicsCode >= 920000 OR naicsCode=336410 )"

		rsDB2.Open SQL, cnDB2
		if not rsDB2.BOF and not rsDB2.EOF then
			Response.Write("<tr><td colspan='2' align='left' class='fontlarge'>")
			if dataField = "" then 
				Response.Write("All NAICS codes:")
				else
					Response.Write("Matches to '" & dataField & "':")
			end if
			Response.Write("<br><u><small><font color='#009900'>Click the code to copy it into the form</font></small></u></td></tr>" & chr(10))
			
			rsDB2.movefirst
			while not rsDB2.EOF
				naicsCode = rsDB2("naicsCode")	
				naicsText = rsDB2("title")
				naicsCodeText = "<a href=""javascript:setCode(" & naicsCode & ",'" & naicsText & "')"" class='linkMed'>" & naicsCode & "</a>"
				Response.Write("<tr><td align='right'>" & naicsCodeText & "</td>" & chr(10))
				Response.Write("<td align='left' class='fontMed'>&nbsp;" & naicsText & "</font></td></tr>" & chr(10))
				rsDB2.MoveNext
			wend
			else
				Response.Write("<tr><td colspan='2' class='fontMed'>No matches were found - Try using partial words also.</td></tr>" )
		end if
		Response.Write("<tr><td colspan='2'>&nbsp;</td></tr>" & chr(10))
		rsDB2.Close
	end if' task = lookUp
	
	if task = "showCategory" then' list codes from a heading
		naicsCode = Request.QueryString("naicsCode")
		if isNumeric(naicsCode) then
'			SQL = "SELECT naicsCode, title FROM naics WHERE naicsCode BETWEEN " & naicsCode & " AND " & naicsCode + 9999
			SQL = "SELECT naicsCode, title FROM codes.naics WHERE naicsCode BETWEEN " & naicsCode & " AND " & naicsCode + 9999
			if session("showGovOnly") then SQL = "SELECT naicsCode, title FROM codes.naics WHERE naicsCode BETWEEN 920000 AND 930000"
			
			rsDB2.Open SQL, cnDB2
			if not rsDB2.BOF and not rsDB2.EOF then
				rsDB2.movefirst
				naicsText = rsDB2("title")
				Response.Write("<tr><td colspan='2' align='left' class='fontlarge'>" & naicsCode & "'s:&nbsp;" & naicsText & "<br><u><small><font color='#009900'>Click the code to copy it into the form</font></small></u></td></tr>" & chr(10))
				while not rsDB2.EOF
					naicsCode = rsDB2("naicsCode")
					naicsText = rsDB2("title")
					naicsCodeText = "<a href=""javascript:setCode(" & naicsCode & ",'" & naicsText & "')"" class='linkMed'>" & naicsCode & "</a>"
					Response.Write("<tr><td align='right'>" & naicsCodeText & "</td>" & chr(10))
					Response.Write("<td align='left' class='fontMed'>&nbsp;" & naicsText & "</td></tr>" & chr(10))
					rsDB2.MoveNext
				wend
			end if
			if session("showGovOnly") then Response.Write("<tr><td align='right'><a href=""javascript:setCode(336410,'Aerospace Product and Parts Manufacturing')"" class='linkMed'>336410</a></td><td align='left' class='fontMed'>&nbsp;Aerospace Product and Parts Manufacturing</td></tr>")
			
			Response.Write("<tr><td colspan='2'>&nbsp;</td></tr>" & chr(10))
			rsDB2.Close
		end if
	end if' task = showCategory
	
	
'	list category headings
	Response.Write("<tr><td colspan='2' align='left' class='fontlarge'>NAICS Categories:<br><u><small><font color='#009900'>Click the code to view all titles in a category</font></small></u></td></tr>" & chr(10))
'	SQL = "SELECT naicsCode, title FROM naics WHERE ( naicsCode=110000 " & whereSQL & ") ORDER BY naicsCode"
	if session("showGovOnly") then
		SQL = "SELECT naicsCode, title FROM codes.naics WHERE naicsCode=920000" ' OR naicsCode=336410 ORDER BY naicsCode DESC"
		else
			for c = 120000 to 919999 step 10000 ' ignore government codes
				whereSQL = whereSQL & " OR naicsCode=" & c ' & " OR naicsCode=" & c+10
			next
			whereSQL = mid(whereSQL,5) ' remove first ' OR'
			SQL = "SELECT naicsCode, title FROM codes.naics WHERE " & whereSQL & " ORDER BY naicsCode"
	end if
	
'	Response.Write("SQL=" & sql)
	rsDB2.Open SQL, cnDB2
	if not rsDB2.BOF and not rsDB2.EOF then' matchs found
		rsDB2.movefirst
		while not rsDB2.EOF
			naicsCode = rsDB2("naicsCode")
			naicsText = rsDB2("title")
			Response.Write("<tr><td align='right'><a href='lookup_naics.asp?task=showCategory&naicsCode=" & naicsCode & "' class='linkMed'>" & naicsCode & "</a></td>" & chr(10))
			Response.Write("<td class='fontMed'>&nbsp;" & naicsText & "</td></tr>" & chr(10))
			rsDB2.MoveNext
		wend
		if session("showGovOnly") then Response.Write("<tr><td align='right'><a href=""javascript:setCode(336410,'Aerospace Product and Parts Manufacturing')"" class='linkMed'>336410</a></td><td align='left' class='fontMed'>&nbsp;Aerospace Product and Parts Manufacturing</td></tr>")
			
	end if
	Response.Write("<tr><td colspan='2'>&nbsp;</td></tr>" & chr(10))
	rsDB2.Close



	cnDB2.Close
	set cnDB2 = Nothing
	set rsDB2 = Nothing
%>

</table>
</center></div>

<p align="center"><a href="javascript:print();" class="linkMed"><img src="../images/system/icon_print.gif" width="18" height="18" border="0">Print This Page</a><img src="../images/system/icon_print.gif" width="18" height="18" border="0"></a><br>
<a href="javascript:opener.window.focus();window.close();" class="linkMed"><img src="../images/system/icon_close.gif" width="18" height="18" border="0">Close This Window<img src="../images/system/icon_close.gif" width="18" height="18" border="0"></a></p>

</body>
</html>

<%
	function findSQL(SQL)
		rsDB2.Open SQL, cnDB2
		if not rsDB2.BOF and not rsDB2.EOF then' matchs found
			rsDB2.movefirst
			while not rsDB2.EOF
				naicsCode = rsDB2("naicsCode")
				naicsText = rsDB2("title")
				Response.Write( "<a href='website_database_tools.asp?task=naics&naicsCode=" & naicsCode & "&ID=" & ID & "'>" & naicsCode & "</a>&nbsp;&nbsp; " & naicsText & "<br>" )
				rsDB2.MoveNext
			wend
			else
				Response.Write( "<tr><td colspan='2' class='fontMed'>No matches were found - Try using partial words also.</td></tr>" )
		end if
		rsDB2.Close
	end function
								
	function findMatch(searchText)
		SQL = "SELECT naicsCode, title FROM naics WHERE title LIKE '%" & searchText & "%'"
		call findSQL(SQL)
	end function
	
	%>