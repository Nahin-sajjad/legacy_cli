<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_spss.asp'-->

<%
'	+++++	Define page vars
	tableWidth = 600
	colSpan = 2

	pageTitle = "Export Instrument Data to a Data File"
	basePageTitle = "<a href='tools.asp' class='linkHeading'>Tools:</a>&nbsp;"
	
	task = Request.QueryString("task")

	ASI = checkNull(Request.Form("ASI"),"t/f")
	OASI = checkNull(Request.Form("OASI"),"t/f")
	use900s = checkNull(Request.Form("use900s"),"t/f")
	use9999s = checkNull(Request.Form("use9999s"),"t/f")
	groupCodes = trim(Request.Form("groupCodes"))
'	if task = "" then use9999s = true

	userPrivacy = checkNull(Request.Form("userPrivacy"),"t/f")

	set rsDB = Server.CreateObject("ADODB.Recordset")
	
'	Create an array from the spss db table info	for the OLD SPSS fields to output
	Set cnDB = Server.CreateObject("ADODB.Connection")
	cnDB.Open codesConn
	Set rstGetRows = cnDB.Execute("SELECT spss.oldSpssOrder, spss.columnName, spss.spssColumnName, spss.validationCode, spss.oldSpssColumnPos, spss.oldSpssColumnWidth, spss.privateData FROM spss WHERE oldSpssInclude=true ORDER BY oldSpssOrder ASC")
	if not rstGetRows.bof and not rstGetRows.eof then
		demogOld = rstGetRows.GetRows() ' make array (6,x) 0=order, 1=cName, 2=spssCname, 3=valCode, 4=colPos, 5=colWidth, 6=privateData
		rstGetRows.Close
		else
			dim demogOld(6,0)
	end if
	Set rstGetRows = Nothing
	cnDB.Close
	Set cnDB = Nothing
	demogOldCount = UBound(demogOld, 2) + 1 ' add 1 to compensate for starting at 0
	
'	Create an array from the spss db table info	for the SPSS fields to output
	Set cnDB = Server.CreateObject("ADODB.Connection")
	cnDB.Open codesConn
	Set rstGetRows = cnDB.Execute("SELECT spss.spssOrder, spss.columnName, spss.spssColumnName, spss.validationCode, spss.spssColumnPos, spss.spssColumnWidth, spss.privateData FROM spss WHERE spssInclude=true ORDER BY spssOrder ASC")
	if not rstGetRows.bof and not rstGetRows.eof then
		demog = rstGetRows.GetRows() ' make array (6,x) 0=order, 1=cName, 2=spssCname, 3=valCode, 4=colPos, 5=colWidth, 6=privateData
		rstGetRows.Close
		else
			dim demog(6,0)
	end if
	Set rstGetRows = Nothing
	cnDB.Close
	Set cnDB = Nothing
	demogCount = UBound(demog, 2) + 1 ' add 1 to compensate for starting at 0
	
'	+++++	Create the column heading line
	spssColumnHead = ""
	for c = 0 to demogCount-1'-1 ' subtract 1 because the array starts at zero, and 1 to ignore the 45 questions in the last field
		spssColumnHead = spssColumnHead & "," & demog(2,c)
'		Response.Write("<br>c=" & c & ": order=" & demog(0,c) & ": demog(2,c)=" & demog(2,c))
	next
	
'	for c = 1 to 45 ' add question columns
'		spssColumnHead = spssColumnHead & ",q" & c
'	next

	spssColumnHead = mid(spssColumnHead,2) ' remove starting comma
	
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

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 280px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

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

	if ASI then
		lblSQL = "((contact.lblVersion='13R') AND inventory_values.q1 IS NOT NULL)"
		fileEx = "_ASI"
	end if
	
	if OASI then
		lblSQL = "((contact.lblVersion='13O') AND inventory_values.q1 IS NOT NULL)"
		fileEx = "_OASI"
	end if
	
	if ASI and OASI then
		lblSQL = "(((contact.lblVersion='13O') OR (contact.lblVersion='13R')) AND inventory_values.q1 IS NOT NULL)"
		fileEx = "_ASI_OASI"
	end if

	selectSQL = "SELECT contact.*, userInfo.*, demog.*, inventory_values.*"
	fromSQL = " FROM ((contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN inventory_values ON contact.ID = inventory_values.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID"

	if task = "create" then
		msgCode = ""
		if not ASI and not OASI then msgCode = "1" ' display error mesage
	
		if msgCode = "" then ' no error, create data file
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

'				Include participant ID#, name, and personal info in datafile?
			

				SQL = selectSQL & fromSQL & whereSQL & " AND activeRecord=true ORDER BY lastName"' contact.ID"
				datafileName = "spss_all_groups" & fileEx & ".asi"
				call makeDatafile (SQL,datafileName,userPrivacy) ' functions_spss
				
				else ' use specific groups only
					gCount = 0
					for c = 1 to len(groupCodes)
						if mid(groupCodes,c,1) = "," then gCount = gCount + 1
					next
					gCount = gCount + 1
		
					if gCount = 1 and isNumeric(groupCodes) then ' only one group entered
						theGroups = "(contact.groupCode=" & int(groupCodes) & ")"
						datafileName = "spss_group_" & groupCodes & fileEx & ".asi"
						fromGroups = "from group " & groupCodes
						else ' more than one group
							datafileName = "spss_groups" & fileEx & ".asi"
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

					whereSQL = " WHERE " & lblSQL & " AND (" & theGroups & ") AND activeRecord=true"
					SQL = selectSQL & fromSQL & whereSQL & " ORDER BY lastName"' contact.ID"
				
					call makeDatafile(SQL,datafileName,userPrivacy) ' functions_spss
					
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
	if task <> "create" then ' first time to page
		userPrivacy = true ' keep private info from the data file by default
%>
  <tr>
	<td colspan='<%=colSpan%>' valign='bottom'><font class='fontLarge'>Create a raw data file from inventory data:</font><br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'></td>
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
		<li>Personal data for participants like ASI ID #'s, name, address, email, etc., is confidential so this information should not be included in raw data files except in special cases.</li>
		<li>Enter 9001 in the 'Include these specific groups only' field and create the data file to generate a file for the Factor Analysis project.</li>
	</ul></td>
  </tr>
<%
	end if

%>
</table>
</center></div>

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
	<td align="right">Keep personal participant info private:&nbsp;</td>
	<td><input type="checkbox" name="userPrivacy" value="true"<% if userPrivacy then Response.Write(" checked")%>>&nbsp;Yes</td>
  </tr>
  <tr>
	<td align="right">Include these specific groups only:&nbsp;</td>
	<td><input type="text" name="groupCodes" class='editFormTextFormat' size="40" value='<%=groupCodes%>'></td>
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