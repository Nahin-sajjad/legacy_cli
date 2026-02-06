<!--#include virtual='/ssi/dbconn.asp'-->

<%
'	version 8.0 5/14/2004
	Response.Buffer = true

	task = Request.QueryString("task")
	dataField = Request.Form("employers_field")
	
	Set cnDB2 = Server.CreateObject("ADODB.Connection")' codes.mdb connection
'	cnDB2.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & codesPath & ";"
	cnDB2.Open codesConn
	Set rsDB2 = Server.CreateObject("ADODB.Recordset")
		
%>

<html>

<head>
<title>ASI - Standard Industrial Classification - SIC - lookup utility</title>
<script language="JavaScript">
<!--
	function setCode(sicCode,sicText) {// set form field in admin/inventory_edit.asp or instruments/section3.asp
	<%if session("passAccess") then ' don't use confirm window if an admin is logged in
		response.write("{")
		else
			response.write("if (confirm('This will set the SIC code to ' + sicText + ' (' + sicCode + ')')) {")
	end if %>
			opener.document.forms[0].employers_field.value = sicCode;
			opener.document.forms[0].employers_field_text.value = sicText;
			window.close();
			}
	}
	
	function sicClose() {
	//	window.open('http://assess.connectiveleadership.com/index.asp','index','toolbar,location,status,menubar,scrollbars,resizeable,width=640,height=400')
		opener.window.focus();window.close();
		}
	
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif" onLoad="document.forms[0].employers_field.focus()">

<form method="post" action="lookup_sic.asp?task=lookUp">

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="580">
  <tr>
	<td colspan="2" align="center"><a href="javascript:sicClose()"><img src="../images/banner_asi.gif" alt="Go to the CLI home page" border="0" width="580" height="74"></a></td>
  </tr>
  <tr>
	<td colspan="2" class="fontHeading">Standard Industrial Classification (SIC) lookup utility</font></td>
  </tr>
  <tr>
	<td colspan="2"><hr></td>
  </tr>
  <tr>
	<td><font class="fontLarge">Search for:&nbsp;</font><input type="text" name="employers_field" size="20" value="<%=dataField%>">&nbsp;<img src="images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="javascript:document.forms[0].submit();" class="linkMed">Search</a></td>
	<td align="right"><img src="images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="lookup_sic.asp?task=lookUp" class="linkMed">List all SIC codes</a>&nbsp;&nbsp;</font></td>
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
		SQL = "SELECT sicCode, title FROM sic WHERE title LIKE '%" & dataField & "%'"
		rsDB2.Open SQL, cnDB2
		if not rsDB2.BOF and not rsDB2.EOF then
			Response.Write("<tr><td colspan='2' align='left' class='fontlarge'>")
			if dataField = "" then 
				Response.Write("All SIC codes:")
				else
					Response.Write("Matches to '" & dataField & "':")
			end if
			Response.Write("<br><u><small>Click the code to copy it into the form</small></u></td></tr>" & chr(10))
			
			rsDB2.movefirst
			while not rsDB2.EOF
				sicCode = rsDB2("sicCode")	
				sicText = rsDB2("title")
				sicCodeText = "<a href=""javascript:setCode(" & sicCode & ",'" & sicText & "')"">" & sicCode & "</a>"
				Response.Write("<tr><td align='right'>" & sicCodeText & "</td>" & chr(10))
				Response.Write("<td align='left' class='fontMed'>&nbsp;" & sicText & "</font></td></tr>" & chr(10))
				rsDB2.MoveNext
			wend
			else
				Response.Write("<tr><td colspan='2' class='fontMed'>No matches were found - Try using partial words also.</td></tr>" )
		end if
		Response.Write("<tr><td colspan='2'>&nbsp;</td></tr>" & chr(10))
		rsDB2.Close
	end if' task = lookUp
	
	if task = "showCategory" then' list codes from a heading
		sicCode = Request.QueryString("sicCode")
		if isNumeric(sicCode) then
			SQL = "SELECT sicCode, title FROM sic WHERE sicCode BETWEEN " & sicCode & " AND " & sicCode + 99
			rsDB2.Open SQL, cnDB2
			if not rsDB2.BOF and not rsDB2.EOF then
				rsDB2.movefirst
				sicText = rsDB2("title")
				Response.Write("<tr><td colspan='2' align='left' class='fontlarge'>" & sicCode & "'s:&nbsp;" & sicText & "<br><u><small>Click the code to copy it into the form</small></u></td></tr>" & chr(10))
				while not rsDB2.EOF
					sicCode = rsDB2("sicCode")
					sicText = rsDB2("title")
					sicCodeText = "<a href=""javascript:setCode(" & sicCode & ",'" & sicText & "')"" class='linkMed'>" & sicCode & "</a>"
					Response.Write("<tr><td align='right'>" & sicCodeText & "</td>" & chr(10))
					Response.Write("<td align='left' class='fontMed'>&nbsp;" & sicText & "</td></tr>" & chr(10))
					rsDB2.MoveNext
				wend
			end if
			Response.Write("<tr><td colspan='2'>&nbsp;</td></tr>" & chr(10))
			rsDB2.Close
		end if
	end if' task = showCategory
	
	
'	list category headings
	Response.Write("<tr><td colspan='2' align='left' class='fontlarge'>SIC Categories:<br><u><small>Click the code to view all titles in a category</small></u></td></tr>" & chr(10))
	for c = 100 to 9700 step 100
		whereSQL = whereSQL & " OR sicCode=" & c
	next
	SQL = "SELECT sicCode, title FROM sic WHERE ( sicCode=1000 " & whereSQL & ") ORDER BY sicCode"
	
	rsDB2.Open SQL, cnDB2
	if not rsDB2.BOF and not rsDB2.EOF then' matchs found
		rsDB2.movefirst
		while not rsDB2.EOF
			sicCode = rsDB2("sicCode")
			sicText = rsDB2("title")
			Response.Write("<tr><td align='right'><a href='lookup_sic.asp?task=showCategory&sicCode=" & sicCode & "' class='linkMed'>" & sicCode & "</a></td>" & chr(10))
			Response.Write("<td class='fontMed'>&nbsp;" & sicText & "</td></tr>" & chr(10))
			rsDB2.MoveNext
		wend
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
				sicCode = rsDB2("sicCode")
				sicText = rsDB2("title")
				Response.Write( "<a href='website_database_tools.asp?task=sic&sicCode=" & sicCode & "&ID=" & ID & "' class='linkMed'>" & sicCode & "</a>&nbsp;&nbsp; " & sicText & "<br>" )
				rsDB2.MoveNext
			wend
			else
				Response.Write( "<tr><td colspan='2' class='fontMed'>No matches were found - Try using partial words also.</td></tr>" )
		end if
		rsDB2.Close
	end function
								
	function findMatch(searchText)
		SQL = "SELECT sicCode, title FROM sic WHERE title LIKE '%" & searchText & "%'"
		call findSQL(SQL)
	end function
	
	%>