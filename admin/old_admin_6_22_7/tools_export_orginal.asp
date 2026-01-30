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

	pageTitle = "Export Instrument Data to a Data File"
	basePageTitle = "<a href='tools.asp' class='linkHeading'>Tools:</a>&nbsp;"
	
	task = Request.QueryString("task")

	ASI = Request.Form("ASI")
	OASI = Request.Form("OASI")
	use900s = Request.Form("use900s")
	use9999s = Request.Form("use9999s")
	if use9999s <> "true" then use9999s = false
	groupCodes = trim(Request.Form("groupCodes"))
	
'	if task = "" then use9999s = true

	pageIconHtml = "<img src='../images/system/icon_system_tools.gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

	
<script language="javascript">
<!--
	function send() {
		if (validate()) {
			document.editForm.submitA.value='Please wait while the data file is created'
			document.editForm.submit();
			}  // Submit form
		}// send
		
	function validate() {		
		if (document.editForm.groupCodes.value.length == 0 ) {
			if (confirm("You are about to create a data file for the entire database and this can take in excess of five minutes. Do you wish to proceed?")) {
				return true;
				} else {
					return false;
					}
			}
		return true;		
		} // validate
//-->
</script>


<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body onload='document.editForm.groupCodes.focus();' background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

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
			Response.Write("<tr><td align='center' class='fontHeading'>&nbsp;<br>Processing....<br>&nbsp;</td></tr>")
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
				datafileName = "all_groups" & fileEx & ".asi"
				call makeDatafile ()
				
				else ' use specific groups only
					gCount = 0
					for c = 1 to len(groupCodes)
						if mid(groupCodes,c,1) = "," then gCount = gCount + 1
					next
					gCount = gCount + 1
		
					if gCount = 1 and isNumeric(groupCodes) then' only one group entered
						theGroups = "(contact.groupCode=" & int(groupCodes) & ")"
						datafileName = "group_" & groupCodes & fileEx & ".asi"
						fromGroups = "from group " & groupCodes
						else ' more than one group
							datafileName = "groups" & fileEx & ".asi"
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
	msgText(1) = "Please select the type of records to include in the data file. Combinations of ASI, OASI, 900 groups and the 9999 group can be selected for the data file."

%>
  <tr>
	<td colspan='<%=colSpan%>' align='center'><%	if msgCode <> "" then Response.Write("<font color='#990000'><img src='../images/system/icon_check.gif'>&nbsp;" & msgText(msgCode) & "<br>&nbsp;</font>")%></td>
  </tr>
<%
	if task <> "create" then
%>
  <tr>
	<td colspan='<%=colSpan%>' valign='bottom'><font class='fontLarge'>Create a .txt file from inventory data:</font><br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>This utility creates a comma delimited data file that<br>can be imported into the <b>SPSS</b> program or Microsoft Excel.
	<ul>
		<li>Records from groups 900-999 and administrator groups 9000 to 9998 are excluded by default.</li>
		<li><b>To create a data file using only specific groups, enter the group numbers in the 'Include these specific groups only' field</b>.  Use commas to enter multiple groups. Ex: 312,333,314,315.</li>
		<li>To create a data file using the entire database leave the 'Include these specific groups only' field blank.</li>
		<li>Change the .asi extension to .txt when saving the new data file.</li>
		<li>Administrator groups 9000 to 9998 records are always excluded but 900 series and 9999 records can be included by selecting the appropriate checkboxes.</li>
		<li>Allow several minutes for the complete data file to be created.</li>
		<li>Enter 9001 in the 'Include these specific groups only' field and create the data file to generate a file for the Factor Analysis project.</li>
	</ul></td>
  </tr>
<%
	end if

%>
</table>
</center></div>
<%
%>

<form method="post" action="tools_export.asp?task=create" id="editForm" name="editForm">
 
<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr>
    <td width="<%=tableWidth-340%>"><img src='../images/spacer.gif' width="<%=tableWidth-340%>" height='1'></td><!--  -->
    <td width="340"><img src='../images/spacer.gif' width="340" height='1'></td><!--  -->
  </tr>
  <tr>
	<td colspan="2" class='fontLarge'>Select the criteria for creating the data file:<br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'></td>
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
	<td colspan="2" align='center'>&nbsp;<br><input type='button' class='submit' value="Create The Data File" onClick="send();" id="submitA" name="submitA"></td>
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
		
			Response.Write("<ul>")
			Response.Write("<li>The file <a href='http://assess.connectiveleadership.com/results/spss/" & datafileName & "' class='linkMed'>" & datafileName & "</a> has been created <font color='#009900'><b>successfully</b></font>.</li>" & chr(10))
			Response.Write("<li><b>Right Click</b> on the filename then choose 'Save As' to download and save the data file.<br>&nbsp;</li>" & chr(10))
			Response.Write("<li>Remember to <b>replace the .asi extension</b> of the filename<br>with .txt when saving the file.</li>" & chr(10))
			Response.Write("<li>The file is saved in the 'results/spss/' folder on the web server.</li>" & chr(10))
			if groupCodes = "9001" then 'factor analysis project  3/8/2002
				Response.Write("<li>" & rCount & " records are in the file for the Factor Analysis group 9001.</li>" & chr(10))
					else
					Response.Write("<li>" & rCount & " records are in the file " & fromGroups & ".</li>" & chr(10))
			end if
			Response.Write("</ul></td></tr>")
			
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
	
	' form and database field names
	dim demog(50,4)
'	0=db column name, 1=value, 2=validation type, 3=SPSS column name, 4=SPSS column width
'	(,2) validation type: 0=drop down, 1=numeric, >1 = length , b = t/f
	
	demog(1,0) = "sex"
	demog(1,2) = 1
	demog(1,3) = "GR"
	demog(1,4) = 1
	
	demog(2,0) = "age"
	demog(2,2) = 1
	demog(2,3) = ""
	demog(2,4) = 2
	
	demog(3,0) = "citizenship"
	demog(3,2) = 0
	demog(3,3) = ""
	demog(3,4) = 3
	
	demog(4,0) = "race"
	demog(4,2) = 0
	demog(4,3) = ""
	demog(4,4) = 99
	
	demog(5,0) = "marital_status"
	demog(5,2) = 0
	demog(5,3) = ""
	demog(5,4) = 1
	
	demog(6,0) = "children"
	demog(6,2) = 1' special case
	demog(6,3) = ""
	demog(6,4) = 1
	
	demog(7,0) = "completed_education"
	demog(7,2) = 0
	demog(7,3) = ""
	demog(7,4) = 2
	
	demog(8,0) = "highest_degree"
	demog(8,2) = 1
	demog(8,3) = ""
	demog(8,4) = 1
	
	demog(9,0) = "other_degree"
	demog(9,2) = 40
	demog(9,3) = ""
	demog(9,4) = 1
	
	demog(10,0) = "degree_field"
	demog(10,2) = 0
	demog(10,3) = ""
	demog(10,4) = 2
	
	demog(11,0) = "student_status"
	demog(11,2) = 0
	demog(11,3) = ""
	demog(11,4) = 1
	
	demog(12,0) = "work_history"
	demog(12,2) = 1
	demog(12,3) = ""
	demog(12,4) = 1
	
	demog(13,0) = "part_time"
	demog(13,2) = 1
	demog(13,3) = ""
	demog(13,4) = 2
	
	demog(14,0) = "full_time"
	demog(14,2) = 1
	demog(14,3) = ""
	demog(14,4) = 2
	
	demog(15,0) = "employed_full_time"
	demog(15,2) = 1
	demog(15,3) = ""
	demog(15,4) = 1
	
	demog(16,0) = "retired"
	demog(16,2) = 1
	demog(16,3) = ""
	demog(16,4) = 2
	
	demog(17,0) = "employed_part_time"
	demog(17,2) = 1
	demog(17,3) = ""
	demog(17,4) = 1
	
	demog(18,0) = "homemaker_part_time"
	demog(18,2) = 1
	demog(18,3) = ""
	demog(18,4) = 1
	
	demog(19,0) = "unemployed"
	demog(19,2) = 1
	demog(19,3) = ""
	demog(19,4) = 1
	
	demog(20,0) = "homemaker_full_time"
	demog(20,2) = 1
	demog(20,3) = ""
	demog(20,4) = 1
	
	demog(21,0) = "volunteer"
	demog(21,2) = 1
	demog(21,3) = ""
	demog(21,4) = 99
	
	demog(22,0) = "level_within_work"
	demog(22,2) = 1
	demog(22,3) = ""
	demog(22,4) = 1
	
	demog(23,0) = "other_level"
	demog(23,2) = 40
	demog(23,3) = ""
	demog(23,4) = 1
	
	demog(24,0) = "years_at_present"
	demog(24,2) = 1
	demog(24,3) = ""
	demog(24,4) = 2
	
	demog(25,0) = "current_occupation_text"
	demog(25,2) = 50
	demog(25,3) = ""
	demog(25,4) = 6
	
	demog(26,0) = "current_job_title"
	demog(26,2) = 50
	demog(26,3) = ""
	demog(26,4) = 99
	
	demog(27,0) = "employer_type"
	demog(27,2) = 1
	demog(27,3) = ""
	demog(27,4) = 1
	
	demog(28,0) = "other_employer"
	demog(28,2) = 40
	demog(28,3) = ""
	demog(28,4) = 99
	
	demog(29,0) = "employers_field_text"
	demog(29,2) = 50
	demog(29,3) = ""
	demog(29,4) = 99
	
	demog(30,0) = "current_occupation" '  soc code - added 3/23/1
	demog(30,2) = 1' current_occupation - soc code
	demog(30,3) = ""
	demog(30,4) = 2
	
	demog(31,0) = "naicsCode" '  naics code - updated 4/28/1
	demog(31,2) = 1' naicsCode - 
	demog(31,3) = ""
	demog(31,4) = 6
	
	demog(32,0) = "MAJOR2" ' added 8/13/1
'					"employers_field" ' SIC code - not used 4/28/1
	demog(32,2) = 0
	demog(32,3) = ""
	demog(32,4) = 99
	
	demog(33,0) = "race1" ' added 3/12/2003 : race category split to allow multi select
	demog(33,2) = "b" ' new race fields added 3/12/2003
	demog(33,3) = ""
	demog(33,4) = 99
	
	demog(34,0) = "race2"
	demog(34,2) = "b"
	demog(34,3) = ""
	demog(34,4) = 99
	
	demog(35,0) = "race3"
	demog(35,2) = "b"
	demog(35,3) = ""
	demog(35,4) = 99
	
	demog(36,0) = "race4"
	demog(36,2) = "b"
	demog(36,3) = ""
	demog(36,4) = 99
	
	demog(37,0) = "race5"
	demog(37,2) = "b"
	demog(37,3) = ""
	demog(37,4) = 99
	
	demog(38,0) = "race6"
	demog(38,2) = "b"
	demog(38,3) = ""
	demog(38,4) = 99
	
	demog(39,0) = "currentCitizen" ' extra fields for foreign version
	demog(39,2) = 1 ' "b" ' numeric then switch to t/f ' new fields for foreign language version 8/1/2003
	demog(39,3) = ""
	demog(39,4) = 99
	
	demog(40,0) = "citizenship_text"
	demog(40,2) = 40
	demog(40,3) = ""
	demog(40,4) = 99
	
	demog(41,0) = "degree_field_text"
	demog(41,2) = 40
	demog(41,3) = ""
	demog(41,4) = 99
	
	demog(42,0) = "MAJOR2_text"
	demog(42,2) = 50
	demog(42,3) = ""
	demog(42,4) = 99
	
'	for c = 1 to 42
'		Response.Write("<br>" & demog(c,0) & "," & demog(c,2) & "," & demog(c,4))
'	next
%>
