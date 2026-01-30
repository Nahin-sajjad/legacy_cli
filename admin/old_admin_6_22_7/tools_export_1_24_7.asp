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
	colSpan = 2

	pageTitle = "Export instrument data to a data file"
	basePageTitle = "<a href='tools.asp' class='linkHeading'>Tools:</a>&nbsp;"
	
	task = Request.QueryString("task")

	ASI = Request.Form("ASI")
	OASI = Request.Form("OASI")
	use900s = Request.Form("use900s")
	use9999s = Request.Form("use9999s")
	if use9999s <> "true" then use9999s = false
	groupCodes = trim(Request.Form("groupCodes"))
	
	if task = "" then use9999s = true

	pageIconHtml = "<img src='../images/system/icon_system_tools.gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="tableStyle1a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr class="heading2">
	<td><img src='../images/spacer.gif' width="<%=tableWidth-50%>" height="1"></td>
	<td><img src='../images/spacer.gif' width="50" height="1"></td>
  </tr>
  <tr class="heading1">
    <td align="left" height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class="heading2">
	<td><img src='../images/spacer.gif' width="<%=tableWidth-250%>" height="1"></td>
	<td><img src='../images/spacer.gif' width="250" height="1"></td>
  </tr>

<%
	set rsDB = Server.CreateObject("ADODB.Recordset")

	if ASI then
		lblSQL = "((contact.lblVersion='13R') AND inventory_values.q1 IS NOT NULL)"
		fileEx = "_ASIs"
	end if
	
	if OASI then
		lblSQL = "((contact.lblVersion='13O') AND inventory_values.q1 IS NOT NULL)"
		fileEx = "_OASIs"
	end if
	
	if ASI and OASI then
		lblSQL = "(((contact.lblVersion='13O') OR (contact.lblVersion='13R')) AND inventory_values.q1 IS NOT NULL)"
		fileEx = "_ASIs_OASIs"
	end if

	selectSQL = "SELECT contact.*, userInfo.*, demog.*, inventory_values.*"
	fromSQL = " FROM ((contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN inventory_values ON contact.ID = inventory_values.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID"

	if task = "create" then
		msgCode = ""
		if not ASI and not OASI then msgCode = "1"
	
		if msgCode = "" then
			Response.Write("<tr><td align='center' class='fontHeading'>&nbsp;<br>Processing....</td></tr>")
			Response.Flush

			server.ScriptTimeout = 1200' 10 minutes
			if groupCodes = "" then ' use all groups but longitudinal (900) and admin groups (9000+ )
				whereSQL = " WHERE " & lblSQL & " AND ((contact.groupCode > 0 AND contact.groupCode < 900) OR (contact.groupCode > 999 ))"
				fromGroups = "from all groups excluding the 900's and 9700's (admin) groups"
				if use900s then
					whereSQL = " WHERE " & lblSQL & " AND contact.groupCode > 0"
					fromGroups = "from all groups including the 900 series groups"
				end if
				
				if use9999s then
					fromGroups = fromGroups & " and including the 9999 group"
					else
						whereSQL = whereSQL & " AND (contact.groupCode < 9999)"
						fromGroups = fromGroups & " and excluding the 9999 group"
				end if
				
				SQL = selectSQL & fromSQL & whereSQL & " ORDER BY contact.ID"
				datafileName = "all_groups" & fileEx & ".zip"
				call makeDatafile ()
				
				else ' use specific groups only
					gCount = 0
					for c = 1 to len(groupCodes)
						if mid(groupCodes,c,1) = "," then gCount = gCount + 1
					next
					gCount = gCount + 1
		
					if gCount = 1 and isNumeric(groupCodes) then' only one group entered
						theGroups = "(contact.groupCode=" & int(groupCodes) & ")"
						datafileName = "group_" & groupCodes & fileEx & ".zip"
						fromGroups = "from group " & groupCodes
						else ' more than one group
							datafileName = "groups" & fileEx & ".zip"
							fromGroups = "from groups "
							comma = 1
							gLen = 0
							for c = 1 to len(groupCodes)
								gLen = gLen + 1
								if mid(groupCodes,c,1) = "," then
									gCode = trim(mid(groupCodes,comma,gLen-1))
									gLen = 0
									comma = c + 1
									if isNumeric(gCode) then
										theGroups = theGroups & "(contact.groupCode=" & int(gCode) & ") OR "
										fromGroups = fromGroups & gCode & ", "
									end if
								end if
							next
							gCode = trim(right(groupCodes,len(groupCodes)-comma+1))
							if isNumeric(gCode) then
								theGroups = theGroups & "(contact.groupCode=" & int(gCode) & ")"
								fromGroups = fromGroups & " and " & gCode
								else
									theGroups = left(theGroups,len(theGroups)-4)
									fromGroups = left(fromGroups,len(fromGroups)-2)
							end if
					end if
					
		'			Response.Write("theGroups=" & theGroups)

					whereSQL = " WHERE " & lblSQL & " AND (" & theGroups & ")"
					SQL = selectSQL & fromSQL & whereSQL & " ORDER BY contact.ID"
				
					call makeDatafile ()
					
			end if 'groupCodes = "" : use all groups
			server.ScriptTimeout = 90' reset to default
			
			else ' msgCode <> ""
		end if ' msgCode = ""
	end if ' task = create

	dim msgText(1)
	msgText(1) = "Please choose to include ASI's or OASI's in the data file."

%>
  <tr>
	<td colspan='<%=colSpan%>' align='center'><%	if msgCode <> "" then Response.Write("<font color='#990000'><img src='../images/system/icon_check.gif'>&nbsp;" & msgText(msgCode) & "<br>&nbsp;</font>")%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>' valign='bottom'><font class='fontLarge'>Create a .txt file from inventory data:</font><br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>This utility creates a comma delimited data file that<br>can be imported into the <b>SPSS</b> program or Microsoft Excel.
	<ul>
		<li>Records from groups 900-999 and administrator groups 9000 to 9998 are excluded by default.</li>
		<li>To create a data file using only specific groups, enter the group numbers in the 'Include these specific groups only' field.  Use commas to enter multiple groups. Ex: 312,333,314,315.</li>
		<li>To create a data file using the entire database leave the 'Include these specific groups only' field blank.</li>
		<li>Change the .zip extension to .txt when saving the new data file.</li>
		<li>Administrator groups 9000 to 9998 records are always excluded but 900 series and 9999 records can be included by selecting the appropriate checkboxes.</li>
		<li>Allow several minutes for the complete data file to be created.</li>
		<li>Enter 9001 in the 'Include these specific groups only' field and create the data file to generate a file for the Factor Analysis project.</li>
	</ul></td>
  </tr>
</table>
</center></div>

<form method="post" action="tools_export.asp?task=create" id="createDatafile" name="createDatafile">
 
<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr>
    <td width="<%=tableWidth-340%>"><img src='../images/spacer.gif' width="<%=tableWidth-340%>" height='1'></td><!--  -->
    <td width="340"><img src='../images/spacer.gif' width="340" height='1'></td><!--  -->
  </tr>
  <tr>
	<td colspan="2" class='fontLarge'>&nbsp;<br>Select the criteria for creating the data file:<br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'></td>
  </tr>
  <tr>
	<td align="right">Include ASI inventories:&nbsp;</td>
	<td><input type="checkbox" name="ASI" value="true"<% if ASI then Response.Write(" checked")%>>&nbsp;Yes</td>
  </tr>
  <tr>
	<td align="right">Include OASI inventories:&nbsp;</td>
	<td><input type="checkbox" name="OASI" value="true"<% if OASI then Response.Write(" checked")%>>&nbsp;Yes</td>
  </tr>
  <tr>
	<td align="right">Include 900 (longitudinal study) groups:&nbsp;</td>
	<td><input type="checkbox" name="use900s" value="true"<% if use900s then Response.Write(" checked")%>>&nbsp;Yes</td>
  </tr>
  <tr>
	<td align="right">Include 9999 (web site visitors) group:&nbsp;</td>
	<td><input type="checkbox" name="use9999s" value="true"<% if use9999s then Response.Write(" checked")%>>&nbsp;Yes</td>
  </tr>
  <tr>
	<td align="right">Include these specific groups only:&nbsp;</td>
	<td><input type="text" name="groupCodes" size="40" value='<%=groupCodes%>'></td>
  </tr>
  <tr>
	<td colspan="2" align='center'>&nbsp;<br><input type='submit' class='submit' value="Create The Data File" onClick="document.createDatafile.submit.value='Please wait while the data file is created'" id="submit" name="submit"></td>
  </tr>
 </table>
</center></div>

</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
<%

	sub makeDatafile()
		Response.Write("<tr><td colspan='" & colSpan & "'><font class='fontLarge'>Datafile status:</font><br><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'>" & chr(10))

		if groupCodes = "9001" then SQL="SELECT contact.*, userInfo.*, demog.*, inventory_values.*, factorA.* FROM (((contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN inventory_values ON contact.ID = inventory_values.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID) INNER JOIN factorA ON contact.ID = factorA.ID WHERE (contact.lblVersion='13R') AND ((contact.groupCode=9001)) ORDER BY contact.ID" 'factor analysis project  3/8/2002
'		Response.Write("SQL=" & SQL)
		rsDB.Open SQL, instConn, 1,3
		if not rsDB.EOF and not rsDB.BOF then ' records found
			if groupCodes = "" then rsDB.Filter = "groupCode < 9000 OR groupCode > 9998"' exclude admin group
			rCount = 0
			spssFile = Server.MapPath("/results") & "\spss\" & datafileName
			Set fs = Server.CreateObject("Scripting.FileSystemObject")
			fs.CreateTextFile spssFile
			set f = fs.GetFile(spssFile)
			set ts = f.OpenAsTextStream(2,-2)' if a file exists, overwrite it

			while not rsDB.EOF' create an SPSS line
				rCount = rCount + 1
				lblVersion = right(rsDB("lblVersion"),1)

				string1 = "13," & lblVersion & "," & rsDB("groupCode") & "," & rsDB("contact.ID") & "," & rsDB("sex") & "," & rsDB("age") & "," & rsDB("citizenship") & "," &rsDB("marital_status") & "," & rsDB("MYRS") & "," & rsDB("children") & "," & rsDB("ORDER") & "," & rsDB("SIBS") & "," & rsDB("completed_education") & ","

				string2 = rsDB("highest_degree") & "," & rsDB("degree_field") & "," & rsDB("MAJOR2") & "," & rsDB("student_status") & "," & rsDB("work_history") & "," & rsDB("part_time") & "," & rsDB("full_time") & ","

				string3 = rsDB("employed_full_time") & "," & rsDB("employed_part_time") & "," & rsDB("unemployed") & "," & rsDB("retired") & "," & rsDB("homemaker_full_time") & "," & rsDB("volunteer") & "," & rsDB("level_within_work") & "," & rsDB("years_at_present") & ","

				string4 = rsDB("current_occupation") & "," & rsDB("employer_type") & "," & rsDB("employers_field") & ","

				string5 = rsDB("homemaker_part_time")

				string6 = ""
				for c = 1 to 45
					string6 = string6 & "," & rsDB("q" & c)
				next
			
				if groupCodes = "9001" then 'factor analysis project  3/8/2002
					for c = 46 to 50
						string6 = string6 & "," & rsDB("q" & c)
					next
				end if
				
				string7 = "," & noComma(rsDB("current_occupation_text")) & "," & noComma(rsDB("current_job_title")) & "," & noComma(rsDB("employers_field_text")) & "," & rsDB("TENURE") & "," & rsDB("race") & "," & noComma(rsDB("whoEntered")) & ","
				
				string8 = rsDB("style1") & "," & rsDB("style2") & "," & rsDB("style3") & "," & rsDB("style4") & "," & rsDB("style5") & "," & rsDB("style6") & "," & rsDB("style7") & "," & rsDB("style8") & "," & rsDB("style9") & "," & rsDB("cMean") & ","
				
				string9 = noComma(rsDB("lastName")) & "," & noComma(rsDB("firstName")) & "," & noComma(rsDB("address")) & "," & noComma( (rsDB("city") & " " & rsDB("state") & " " & rsDB("zip"))) & "," & noComma(rsDB("email")) & "," & rsDB("naicsCode") & "," & noComma(rsDB("lblDate"))
'				lblDate added 3/12/2002
				
				newString = string1 & string2 & string3 & string4 & string5 & string6 & string7 & string8 & string9
				
				ts.WriteLine(newString) 'Write results.asi file w/line feed
				rsDB.MoveNext
			wend
			rsDB.Close
			Set rsDB = Nothing
	
			ts.close
			Set	fs = nothing
			Set f = nothing
			Set ts = nothing	
		
			Response.Write("<ul><li>The file '<a href='http://assess.connectiveleadership.com/results/spss/" & datafileName & "' class='linkMed'>" & datafileName & "</a>' has been created <font color='#009900'><b>successfully</b></font>.</li>" & chr(10))
			Response.Write("<li>The file is saved in the 'results/spss/' folder on the web server.</li>" & chr(10))
			if groupCodes = "9001" then 'factor analysis project  3/8/2002
				Response.Write("<li>" & rCount & " records are in the file for the Factor Analysis group 9001.</li>" & chr(10))
					else
					Response.Write("<li>" & rCount & " records are in the file " & fromGroups & ".</li>" & chr(10))
			end if
			Response.Write("<li>Click on the filename to download the file to your computer.</li><li>Remember to <b>replace the .zip extension</b> of the filename<br>with .txt when saving the file.</li></ul><br>&nbsp;</td></tr>" & chr(10))

			else' no records
				Response.Write("<ul><li><font color='#990000'>No records for this group could be found.</font></li>" & chr(10))
				Response.Write("<li>Make sure that ASI's or OASI's exist for the group<br>you are attempting to make an SPSS file for.</li></ul><br>&nbsp;</td></tr>" & chr(10))

		end if'	not rsDB.EOF and not rsDB.BOF
	end sub
	
	function noComma(textString)
		if isNull(textString) then
			textString = ""
			else
				textString = replace(textString,",",";")' replace ,
				textString = replace(textString,chr(34),";") ' replace "
				textString = replace(textString,chr(39),";") ' replace '
		end if
		noComma = textString
	end function
%>
