<!--#include virtual='/ssi/dbconn.asp'-->

<%
'	version 8.0 5/14/2004
'	8/16/2003 - code added to display gov only codes or all but gov codes : use style sheet

	Response.Buffer = true

	task = Request.QueryString("task")
	dataField = Request.Form("current_occupation")
	if Request.querystring("dataField") <> "" then dataField = Request.querystring("dataField")

	midLevel = Request.QueryString("midLevel")
	upperLevel = Request.QueryString("upperLevel")
	govWorker = Request.QueryString("govWorker")
	
	if Request.QueryString("reset") = "true" then
		session("showAllSOC") = false
		session("showGovOnly") = false
		if midLevel = "" and upperLevel = "" and govWorker = "" then session("showAllSOC") = true
	end if	
	
	if govWorker <> "" then ' first time thru lookup utility
		session("showGovOnly") = false
		if govWorker = "true" and ( midLevel = "true" or upperLevel = "true" ) then session("showGovOnly") = true
	end if
	
	Set cnDB2 = Server.CreateObject("ADODB.Connection")' codes.mdb connection
'	cnDB2.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & codesPath & ";"
	cnDB2.Open codesConn
	Set rsDB2 = Server.CreateObject("ADODB.Recordset")
		
%>

<html>

<head>
<title>ASI - Standard Occupational Code (SOC) lookup utility</title>
<script language="JavaScript">
<!--

	function setCode(socCode,socText) {// set form field in admin/inventory_edit.asp or instruments/section3.asp
	<%if session("passAccess") then ' don't use confirm window if an admin is logged in
		response.write("{")
		else
			response.write("if (confirm('This will set the SOC code to ' + socText + ' (' + socCode + ')')) {")
	end if %>
			opener.document.editForm.current_occupation.value = socCode;
			if ( opener.document.editForm.current_occupation_text.value == '' ) {
				opener.document.editForm.current_occupation_text.value = socText;
				} else {
					if (confirm('Should the text you entered for current occupation be updated?')) {
						opener.document.editForm.current_occupation_text.value = socText;}
						}
			window.close();
			}
		}
	
	function socClose() {
	//	window.open('http://assess.connectiveleadership.com/index.asp','index','toolbar,location,status,menubar,scrollbars,resizeable,width=640,height=400')
		opener.window.focus();window.close();
		}
	
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif" onLoad="document.forms[0].current_occupation.focus()">

<form method="post" action="lookup_soc.asp?task=lookUp">

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="580">
  <tr>
	<td colspan="2" align="center"><a href="javascript:socClose()"><img src="../images/banner_asi.gif" alt="Go to the CLI home page" border="0" width="580" height="74"></a></td>
  </tr>
  <tr>
	<td colspan="2" class="fontHeading">Standard Occupational Code (SOC) lookup utility</td>
  </tr>
  <tr>
	<td colspan="2"><hr></td>
  </tr>
  <tr>
	<td><font class="fontLarge">Search for:&nbsp;</font><input type="text" name="current_occupation" size="20" value="<%=dataField%>">&nbsp;<img src="images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="javascript:document.forms[0].submit();" class="linkMed">Search</a></td>
	<td align="right"><img src="images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="lookup_soc.asp?task=lookUp" class="linkMed">List all SOC codes</a>&nbsp;&nbsp;</font></td>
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
'		SQL = "SELECT socCode, occupation FROM soc WHERE occupation LIKE '%" & dataField & "%' AND socCode > 1199"
		SQL = "SELECT soc.socCode, occupation, socExtra.extraText, socSeeAlso.seeAlso FROM ((codes.soc LEFT JOIN codes.socExtra ON soc.socCode=socExtra.socCode) LEFT JOIN codes.socSeeAlso ON soc.socCode=socSeeAlso.socCode) WHERE ( occupation LIKE '%" & dataField & "%' OR extraText LIKE '%" & dataField & "%' ) AND soc.socCode > 1199"
		if isNumeric(dataField) then SQL = "SELECT soc.socCode, occupation, socExtra.extraText, socSeeAlso.seeAlso FROM ((codes.soc LEFT JOIN codes.socExtra ON soc.socCode=socExtra.socCode) LEFT JOIN codes.socSeeAlso ON soc.socCode=socSeeAlso.socCode) WHERE ( soc.socCode LIKE '%" & dataField & "%' ) AND soc.socCode > 1199"
				

		if session("showAllSOC") then SQL = "SELECT soc.socCode, occupation, socExtra.extraText, socSeeAlso.seeAlso FROM ((codes.soc LEFT JOIN codes.socExtra ON soc.socCode=socExtra.socCode) LEFT JOIN codes.socSeeAlso ON soc.socCode=socSeeAlso.socCode) WHERE ( occupation LIKE '%" & dataField & "%' OR extraText LIKE '%" & dataField & "%' )"
		if session("showAllSOC") and isNumeric(dataField) then SQL = "SELECT soc.socCode, occupation, socExtra.extraText, socSeeAlso.seeAlso FROM ((codes.soc LEFT JOIN codes.socExtra ON soc.socCode=socExtra.socCode) LEFT JOIN codes.socSeeAlso ON soc.socCode=socSeeAlso.socCode) WHERE ( soc.socCode LIKE '%" & dataField & "%' )"

'		if session("showGovOnly") then SQL = "SELECT socCode, occupation FROM soc WHERE occupation LIKE '%" & dataField & "%' AND socCode < 1200"
		if session("showGovOnly") then SQL = "SELECT soc.socCode, occupation, socExtra.extraText, socSeeAlso.seeAlso FROM ((codes.soc LEFT JOIN codes.socExtra ON soc.socCode=socExtra.socCode) LEFT JOIN codes.socSeeAlso ON soc.socCode=socSeeAlso.socCode) WHERE ( occupation LIKE '%" & dataField & "%' OR extraText LIKE '%" & dataField & "%' ) AND soc.socCode < 1200"
		if session("showGovOnly") and isNumeric(dataField) then SQL = "SELECT soc.socCode, occupation, socExtra.extraText, socSeeAlso.seeAlso FROM ((codes.soc LEFT JOIN codes.socExtra ON soc.socCode=socExtra.socCode) LEFT JOIN codes.socSeeAlso ON soc.socCode=socSeeAlso.socCode) WHERE ( soc.socCode LIKE '%" & dataField & "%' ) AND soc.socCode < 1200"
				
		rsDB2.Open SQL, cnDB2
		if not rsDB2.BOF and not rsDB2.EOF then
			Response.Write("<tr><td colspan='2' align='left' class='fontlarge'>")
			if dataField = "" then 
				Response.Write("All SOC codes:")
				else
					Response.Write("Matches to '" & dataField & "':")
			end if
			Response.Write("<br><u><small><font color='#009900'>Click the code to copy it into the form</font></small></u></td></tr>" & chr(10))
			
			rsDB2.movefirst
			while not rsDB2.EOF
				socCode = rsDB2("socCode")	
				socText = rsDB2("occupation") & rsDB2("extraText")
				socSeeAlso = setSeeAlso(rsDB2("seeAlso"))
				if socSeeAlso <> "" then socText = socText & "<br><font color='#990000'>" & socSeeAlso & "</font>"
				socCodeText = "<a href=""javascript:setCode(" & socCode & ",'" & rsDB2("occupation") & "')"" class='linkMed'>" & socCode & "</a>&nbsp;"
				Response.Write("<tr><td valign='top' class='fontMed'>" & socCodeText & "</td>" & chr(10))
				Response.Write("<td align='left' valign='top' class='fontMed'>" & socText & "</td></tr>" & chr(10))
				rsDB2.MoveNext
			wend
			else
				Response.Write("<tr><td colspan='2' class='fontMed'>No matches were found - Try using partial words also.</td></tr>" )
		end if
		Response.Write("<tr><td colspan='2'>&nbsp;</td></tr>" & chr(10))
		rsDB2.Close
	end if' task = lookUp
	
	if task = "showCategory" then' list codes from a heading
		socCode = Request.QueryString("socCode")
		if isNumeric(socCode) then
	'		SQL = "SELECT socCode, occupation FROM soc WHERE socCode BETWEEN " & socCode & " AND " & socCode + 99
			SQL = "SELECT soc.socCode, occupation, socExtra.extraText, socSeeAlso.seeAlso FROM ((codes.soc LEFT JOIN codes.socExtra ON soc.socCode=socExtra.socCode) LEFT JOIN codes.socSeeAlso ON soc.socCode=socSeeAlso.socCode) WHERE soc.socCode BETWEEN " & socCode & " AND " & socCode + 99 & " ORDER BY soc.socCode"
	'		if session("showGovOnly") then SQL = "SELECT socCode, occupation FROM soc WHERE socCode BETWEEN 1000 AND 1199"
			if session("showAllSOC") then SQL = "SELECT soc.socCode, occupation, socExtra.extraText, socSeeAlso.seeAlso FROM ((codes.soc LEFT JOIN codes.socExtra ON soc.socCode=socExtra.socCode) LEFT JOIN codes.socSeeAlso ON soc.socCode=socSeeAlso.socCode) WHERE soc.socCode BETWEEN " & socCode & " AND " & socCode + 99 & " ORDER BY soc.socCode"
			if session("showGovOnly") then SQL = "SELECT soc.socCode, occupation, socExtra.extraText, socSeeAlso.seeAlso FROM ((codes.soc LEFT JOIN codes.socExtra ON soc.socCode=socExtra.socCode) LEFT JOIN codes.socSeeAlso ON soc.socCode=socSeeAlso.socCode) WHERE soc.socCode BETWEEN 1000 AND 1199 ORDER BY soc.socCode"
			
			rsDB2.Open SQL, cnDB2
			if not rsDB2.BOF and not rsDB2.EOF then
				rsDB2.movefirst
				socText = rsDB2("occupation")
				Response.Write("<tr><td colspan='2' align='left' class='fontlarge'>" & socCode & "'s:&nbsp;" & socText & "<br><u><small><font color='#009900'>Click the code to copy it into the form</font></small></u></td></tr>" & chr(10))
				while not rsDB2.EOF
					socCode = rsDB2("socCode")
					socText = rsDB2("occupation") & rsDB2("extraText")
					socSeeAlso = setSeeAlso(rsDB2("seeAlso"))
					if socSeeAlso <> "" then socText = socText & "<br><font color='#990000'>" & socSeeAlso & "</font>"
					socCodeText = "<a href=""javascript:setCode(" & socCode & ",'" & rsDB2("occupation") & "')"" class='linkMed'>" & socCode & "</a>&nbsp;"
					Response.Write("<tr><td valign='top' class='fontMed'>" & socCodeText & "</td>" & chr(10))
					Response.Write("<td align='left' valign='top' class='fontMed'>" & socText & "</td></tr>" & chr(10))
					rsDB2.MoveNext
				wend
			end if
			Response.Write("<tr><td colspan='2'>&nbsp;</td></tr>" & chr(10))
			rsDB2.Close
		end if
	end if' task = showCategory
		
'	list category headings
	Response.Write("<tr><td colspan='2' align='left' class='fontlarge'>SOC Categories:<br><u><small><font color='#009900'>Click the code to view all titles in a category</font></small></u></td></tr>" & chr(10))
'	SQL = "SELECT socCode, occupation FROM soc WHERE ( socCode=1000 " & whereSQL & ") ORDER BY socCode"
	if session("showGovOnly") then
		SQL = "SELECT soc.socCode, occupation, socExtra.extraText, socSeeAlso.seeAlso FROM ((codes.soc LEFT JOIN codes.socExtra ON soc.socCode=socExtra.socCode) LEFT JOIN codes.socSeeAlso ON soc.socCode=socSeeAlso.socCode) WHERE ( soc.socCode=1000) ORDER BY soc.socCode"
		else
			for c = 1200 to 9000 step 100 ' ignore government codes
				whereSQL = whereSQL & " OR soc.socCode=" & c & " OR soc.socCode=" & c+10
			next
			whereSQL = mid(whereSQL,5) ' remove first ' OR'
			SQL = "SELECT soc.socCode, occupation, socExtra.extraText, socSeeAlso.seeAlso FROM ((codes.soc LEFT JOIN codes.socExtra ON soc.socCode=socExtra.socCode) LEFT JOIN codes.socSeeAlso ON soc.socCode=socSeeAlso.socCode) WHERE (" & whereSQL & ") ORDER BY soc.socCode"
			if session("showAllSOC") then SQL = "SELECT soc.socCode, occupation, socExtra.extraText, socSeeAlso.seeAlso FROM ((codes.soc LEFT JOIN codes.socExtra ON soc.socCode=socExtra.socCode) LEFT JOIN codes.socSeeAlso ON soc.socCode=socSeeAlso.socCode) WHERE (soc.socCode=1000 OR soc.socCode=1100 OR " & whereSQL & ") ORDER BY soc.socCode"
	end if
	
	rsDB2.Open SQL, cnDB2
	if not rsDB2.BOF and not rsDB2.EOF then' matchs found
		rsDB2.movefirst
		while not rsDB2.EOF
			socCode = rsDB2("socCode")
			socText = rsDB2("occupation") & rsDB2("extraText")
			Response.Write("<tr><td valign='top' class='fontMed'><a href='lookup_soc.asp?task=showCategory&socCode=" & socCode & "' class='linkMed'>" & socCode & "</a>&nbsp;</td>" & chr(10))
			Response.Write("<td class='fontMed'>" & socText & "</td></tr>" & chr(10))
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
				socCode = rsDB2("socCode")
				socText = rsDB2("occupation")
				Response.Write( "<a href='website_database_tools.asp?task=SOC&socCode=" & socCode & "&ID=" & ID & "'>" & socCode & "</a>&nbsp;&nbsp; " & socText & "<br>" )
				rsDB2.MoveNext
			wend
			else
				Response.Write( "<tr><td colspan='2' class='fontMed'>No matches were found - Try using partial words also.</td></tr>" )
		end if
		rsDB2.Close
	end function
								
	function findMatch(searchText)
		SQL = "SELECT socCode, occupation FROM soc WHERE occupation LIKE '%" & searchText & "%'"
		call findSQL(SQL)
	end function
	
	function setSeeAlso(alsoText)
		if alsoText <> "" and not isNull(alsoText) then
			for c = len(alsoText)-7 to 1 step -1
		'		Response.Write("c=" & mid(alsoText,c,3) & "<br>")
				if mid(alsoText,c,3) = "see" then
					alsoCode = mid(alsoText,c+4,4)
					if isNumeric(alsoCode) then
						if len(alsoText) > c+8 then endOfStringText = mid(alsoText,c+8)
						alsoText = left(alsoText,c-1) & "<a href='lookup_soc.asp?task=lookUp&datafield=" & alsoCode & "' class='linkMed'>" & mid(alsoText,c,8) & "</a>" & endOfStringText
					end if
				end if
			next
			setSeeAlso = alsoText		
			else setSeeAlso = ""
		end if	
	end function
	
%>