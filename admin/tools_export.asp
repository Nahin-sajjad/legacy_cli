<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = false
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_spss2.asp'-->

<%
'	+++++	Define page vars
	tableWidth = 600
	colSpan = 2

	pageTitle = "Export Instrument Data to a Data File"
	basePageTitle = "<a href='tools.asp' class='linkHeading'>Tools:</a>&nbsp;"

	Response.CharSet = "8859-1"
	Response.CodePage = 65001

	task = Request.QueryString("task")

	ASI = checkNull(Request.Form("ASI"),"t/f")
	OASI = checkNull(Request.Form("OASI"),"t/f")
	ASPASI = checkNull(Request.Form("ASPASI"),"t/f")
	ASPOASI = checkNull(Request.Form("ASPOASI"),"t/f")
	ASI360MALE = checkNull(Request.Form("ASI360MALE"),"t/f")
	ASI360FEMALE = checkNull(Request.Form("ASI360FEMALE"),"t/f")
	ASPASI360MALE = checkNull(Request.Form("ASPASI360MALE"),"t/f")
	ASPASI360FEMALE = checkNull(Request.Form("ASPASI360FEMALE"),"t/f")
	ASSETORIGINAL = checkNull(Request.Form("ASSETORIGINAL"),"t/f")
	ASSETPOSITION = checkNull(Request.Form("ASSETPOSITION"),"t/f")
	ASSETTASK = checkNull(Request.Form("ASSETTASK"),"t/f")
'jw	use900s = checkNull(Request.Form("use900s"),"t/f")
	use9999s = checkNull(Request.Form("use9999s"),"t/f")
	groupCodes = trim(Request.Form("groupCodes"))
'	if task = "" then use9999s = true

	userPrivacy = checkNull(Request.Form("userPrivacy"),"t/f")

	set rsDB = Server.CreateObject("ADODB.Recordset")
	
'	Create an array from the spss db table info	for the OLD SPSS fields to output
	Set cnDB = Server.CreateObject("ADODB.Connection")
	cnDB.Open codesConn
	Set rstGetRows = cnDB.Execute("SELECT spss.oldSpssOrder, spss.columnName, spss.spssColumnName, spss.validationCode, spss.oldSpssColumnPos, spss.oldSpssColumnWidth, spss.privateData FROM codes.spss WHERE oldSpssInclude=1 ORDER BY oldSpssOrder ASC")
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
	'jw test output
	'newrace, newrace1-19: i=38, 58-76; demog(0,i)=83, 103-121 (order)
	'demog(1,i)=db col name; demog(2,i)=spss column name, demog(3,1)=value translation, demog(4,1)=col position, demog(5,1)=col width, demog(6,1)=private data
	'for i=1 to demogOldCount-1
	'	response.write("<br><b>demogOld: </b>" & i & ", " & demogOld(0,i) & ", " & demogOld(1,i) & ", " & demogOld(2,i) & ", " & demogOld(3,i) & ", " & demogOld(4,i) & ", " & demogOld(5,i) & ", " & demogOld(6,i))
	'next
	
'	+++++	Create the column heading line
	oldSpssColumnHead = ""
	for c = 0 to 31 ' subtract 1 because the array starts at zero, and 1 to ignore the 45 questions in the last field
		oldSpssColumnHead = oldSpssColumnHead & "," & demogOld(2,c)
		'Response.Write("<br>c=" & c & ": order=" & demogOld(0,c) & ": demogOld(2,c)=" & demogOld(2,c))
	next
	
	dim spclHdr(45)
	spclHdr(1)="it1"
	spclHdr(2)="si5"
	spclHdr(3)="cr8"
	spclHdr(4)="cd2"
	spclHdr(5)="ei6"
	spclHdr(6)="pi4"
	spclHdr(7)="pd3"
	spclHdr(8)="it1"
	spclHdr(9)="gr7"
	spclHdr(10)="pd3"
	spclHdr(11)="cd2"
	spclHdr(12)="vr9"
	spclHdr(13)="pi4"
	spclHdr(14)="cd2"
	spclHdr(15)="gr7"
	spclHdr(16)="cr8"
	spclHdr(17)="it1"
	spclHdr(18)="ei6"
	spclHdr(19)="vr9"
	spclHdr(20)="si5"
	spclHdr(21)="pd3"
	spclHdr(22)="cd2"
	spclHdr(23)="cr8"
	spclHdr(24)="gr7"
	spclHdr(25)="ei6"
	spclHdr(26)="si5"
	spclHdr(27)="pi4"
	spclHdr(28)="pd3"
	spclHdr(29)="vr9"
	spclHdr(30)="pi4"
	spclHdr(31)="ei6"
	spclHdr(32)="vr9"
	spclHdr(33)="it1"
	spclHdr(34)="cr8"
	spclHdr(35)="si5"
	spclHdr(36)="gr7"
	spclHdr(37)="cd2"
	spclHdr(38)="pd3"
	spclHdr(39)="pi4"
	spclHdr(40)="si5"
	spclHdr(41)="cr8"
	spclHdr(42)="vr9"
	spclHdr(43)="it1"
	spclHdr(44)="ei6"
	spclHdr(45)="gr7"

	for c= 1 to 9
		oldSpssColumnHead = oldSpssColumnHead & ",Q0"&c&Ucase(spclHDR(c))
		'Response.Write("<br>c=" & c & ": order=" & c+31 & ": demogOld(2,c)=Q0" & c)
	next
	for c= 10 to 45
		oldSpssColumnHead = oldSpssColumnHead & ",Q"&c&Ucase(spclHDR(c))
		'Response.Write("<br>c=" & c & ": order=" & c+31 & ": demogOld(2,c)=Q" & c)
	next
	for c = 33 to demogOldCount-1 ' subtract 1 because the array starts at zero, and 1 to ignore the 45 questions in the last field
		oldSpssColumnHead = oldSpssColumnHead & "," & demogOld(2,c)
		'Response.Write("<br>c=" & c & ": order=" & demogOld(0,c) & ": demogOld(2,c)=" & demogOld(2,c))
	next
	oldSpssColumnHead = mid(oldSpssColumnHead,2) ' remove starting comma
	
'	Create an array from the spss db table info	for the SPSS fields to output
	Set cnDB = Server.CreateObject("ADODB.Connection")
	cnDB.Open codesConn
	Set rstGetRows = cnDB.Execute("SELECT spss.spssOrder, spss.columnName, spss.spssColumnName, spss.validationCode, spss.spssColumnPos, spss.spssColumnWidth, spss.privateData FROM codes.spss WHERE spssInclude=1 ORDER BY spssOrder ASC")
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
	'jw test output
	'response.write("<br>&nbsp;<br>")
	'for i=1 to demogCount-1
	'	response.write("<br><b>demog: </b>" & i & ", " & demog(0,i) & ", " & demog(1,i) & ", " & demog(2,i) & ", " & demog(3,i) & ", " & demog(4,i) & ", " & demog(5,i) & ", " & demog(6,i))
	'next
	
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
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<title><%=application("baseTitle")%><%=pageTitle%></title>
<meta http-equiv="Content-Type" content="text/html; charset=iso-8859-1" />
<script language="javascript">
<!--
	function send() {
		if (validate()) {
			var elem = document.getElementById("tdProcessing");
			elem.innerHTML="<b>Processing..." + getTheDate() + "&nbsp;&nbsp;" + getTheTime() + "<br>Please wait...<br>&nbsp</b>";
			document.editForm.submitA.value='Please wait while the data file is created'
			document.editForm.submit();
		}  // Submit form
	}// send
	
	function validate() {
		<% if continueWrite=1 then 'continue appending data%>
		if (document.editForm.groupCodes.value.length == 0 ) {
			if (confirm("You are about to create a data file for the entire database and this can take in excess of five minutes. Do you wish to proceed?")) {
				return true;
			} else {
				return false;
			}
		}
		<% end if %>
		return true;		
	} // validate
	
	function getTheDate() {
		var currentTime = new Date();
		var month = currentTime.getMonth() + 1;
		var day = currentTime.getDate();
		var year = currentTime.getFullYear();
		return month + "/" + day + "/" + year;
	}
	
	function getTheTime() {
		var ct;
		var currentTime = new Date();
		var hours = currentTime.getHours();
		var minutes = currentTime.getMinutes();
		if (minutes < 10) { minutes = "0" + minutes; }
		ct = hours + ":" + minutes + " ";
		if(hours > 11) {
			ct += "PM";
		} else {
		ct += "AM";
		}
		return ct;
	}
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 280px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onload='document.editForm.groupCodes.focus();' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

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
  <tr>
  <td id="tdProcessing"></td>
  </tr>

<%

	lblSQL = "("
	fileEx = ""
	if ASI then
		IF lblSQL <> "(" THEN lblSQL = lblSQL & " OR" ELSE lblSQL = lblSQL & "( "
		lblSQL = lblSQL & " (contact.lblVersion='13R')"
		fileEx = fileEx & "_ASI"
	end if
	
	if OASI then
		IF lblSQL <> "(" THEN lblSQL = lblSQL & " OR" ELSE lblSQL = lblSQL & "( "
		lblSQL =lblSQL & " (contact.lblVersion='13O')"
		fileEx = fileEx & "_OASI"
	end if

	if ASPASI then
		IF lblSQL <> "(" THEN lblSQL = lblSQL & " OR" ELSE lblSQL = lblSQL & "( "
		lblSQL = lblSQL & " (contact.lblVersion='13AR')"
		fileEx = fileEx & "_ASPASI"
	end if
	
	if ASPOASI then
		IF lblSQL <> "(" THEN lblSQL = lblSQL & " OR" ELSE lblSQL = lblSQL & "( "
		lblSQL = lblSQL & " (contact.lblVersion='13AO')"
		fileEx = fileEx & "_ASPOASI"
	end if

	if ASI360MALE then
		IF lblSQL <> "(" THEN lblSQL = lblSQL & " OR" ELSE lblSQL = lblSQL & "( "
		lblSQL = lblSQL & " (contact.lblVersion='13EM')"
		fileEx = fileEx & "_ASI360MALE"
	end if
	
	if ASI360FEMALE then
		IF lblSQL <> "(" THEN lblSQL = lblSQL & " OR" ELSE lblSQL = lblSQL & "( "
		lblSQL = lblSQL & " (contact.lblVersion='13EF')"
		fileEx = fileEx & "_ASI360FEMALE"
	end if

	if ASPASI360MALE then
		IF lblSQL <> "(" THEN lblSQL = lblSQL & " OR" ELSE lblSQL = lblSQL & "( "
		lblSQL = lblSQL & " (contact.lblVersion='13AEM')"
		fileEx = fileEx & "_ASPASI360MALE"
	end if
	
	if ASPASI360FEMALE then
		IF lblSQL <> "(" THEN lblSQL = lblSQL & " OR" ELSE lblSQL = lblSQL & "( "
		lblSQL = lblSQL & " (contact.lblVersion='13AEF')"
		fileEx = fileEx & "_ASPASI360FEMALE"
	end if

	if ASSETORIGINAL then
		IF lblSQL <> "(" THEN lblSQL = lblSQL & " OR" ELSE lblSQL = lblSQL & "( "
		lblSQL = lblSQL & " (contact.lblVersion='13A')"
		fileEx = fileEx & "_ASSETORIGINAL"
	end if	

	if ASSETPOSITION then
		IF lblSQL <> "(" THEN lblSQL = lblSQL & " OR" ELSE lblSQL = lblSQL & "( "
		lblSQL = lblSQL & " (contact.lblVersion='13PA')"
		fileEx = fileEx & "_ASSETPOSITION"
	end if

	if ASSETTASK then
		IF lblSQL <> "(" THEN lblSQL = lblSQL & " OR" ELSE lblSQL = lblSQL & "( "
		lblSQL = lblSQL & " (contact.lblVersion='13TA')"
		fileEx = fileEx & "_ASSETTASK"
	end if	


	
'	if ASI and OASI then
'		lblSQL = "( ( (contact.lblVersion='13O') OR (contact.lblVersion='13R') )"
'		lblSQL = lblSQL & AND inventory_values.q1 IS NOT NULL )"
'		fileEx = fileEx & "_ASI_OASI"
'	end if
	lblSQL = lblSQL & ") AND inventory_values.q1 IS NOT NULL )"

	selectSQL = "SELECT contact.*, userInfo.*, demog.*, inventory_values.*"
	fromSQL = " FROM ((instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.inventory_values ON contact.ID = inventory_values.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID"
'response.write "lblSQL = " & lblSQL
'response.write "<br>fileEx = " & fileEx

	if task = "create" then
		msgCode = ""
		if not ASI and not OASI and not ASPASI and not ASPOASI and not ASI360MALE and not ASI360FEMALE and not ASPASI360MALE and not ASPASI360FEMALE and not ASSETORIGINAL and not ASSETPOSITION and not ASSETTASK then msgCode = "1" ' display error mesage
	
		if msgCode = "" then ' no error, create data file
			'Response.Write("<tr><td align='center' class='fontHeading'>&nbsp;<br>Processing...." & Now & "<br>&nbsp;</td></tr>")
			'Response.Flush

			'server.ScriptTimeout = 2400	' 10 minutes
			server.ScriptTimeout = 3600	' seconds -- 60 minutes
			session.Timeout = 60 'minutes
			if groupCodes = "" then ' use all groups but longitudinal (900) and admin groups (9000+ )
'jw				whereSQL = " WHERE " & lblSQL & " AND ((contact.groupCode > 0 AND contact.groupCode < 900) OR (contact.groupCode > 999 ))"
				whereSQL = " WHERE " & lblSQL & " AND (contact.groupCode > 0)"
'jw				fromGroups = "from all groups excluding the 900's and 9700's (admin) groups"
				fromGroups = "from all groups"
'jw				if use900s then
'jw					whereSQL = " WHERE " & lblSQL & " AND contact.groupCode > 0"
'jw					fromGroups = "from all groups including the 900 series groups"
'jw				end if
				
				if use9999s then
					fromGroups = fromGroups & " and including the 9999 group"
				else
						whereSQL = whereSQL & " AND (contact.groupCode < 9999)"
						fromGroups = fromGroups & " and excluding the 9999 group"
				end if

'				Include participant ID#, name, and personal info in datafile?
			
				SQL = selectSQL & fromSQL & whereSQL & " AND activeRecord=1 ORDER BY lastName"' contact.ID"
				datafileName = "spss_all_groups" & fileEx & ".csv"
				call makeDatafile (SQL,datafileName,userPrivacy) ' functions_spss
				
			else ' use specific groups only
				gCount = 0
				for c = 1 to len(groupCodes)
					if mid(groupCodes,c,1) = "," then gCount = gCount + 1
				next
				gCount = gCount + 1
				
				if gCount = 1 and isNumeric(groupCodes) then ' only one group entered
					theGroups = "(contact.groupCode=" & int(groupCodes) & ")"
					datafileName = "spss_group_" & groupCodes & fileEx & ".csv"
					fromGroups = "from group " & groupCodes
				else ' more than one group
					datafileName = "spss_groups" & fileEx & ".csv"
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
				
				whereSQL = " WHERE " & lblSQL & " AND (" & theGroups & ") AND activeRecord=1"
				SQL = selectSQL & fromSQL & whereSQL & " ORDER BY lastName"' contact.ID"
				
'response.write "<br /><b>oldspssColumnHead:</b><br />" & oldspssColumnHead 'jwdelnow
'response.write "<br /><b>spssColumnHead:</b><br />" & spssColumnHead 'jwdelnow
'response.write "<br /><b>sql:</b><br />" & sql 'jwdelnow
'response.end 'jwdelnow
				call makeDatafile(SQL,datafileName,userPrivacy) ' functions_spss
					
			end if 'groupCodes = "" : use all groups
			server.ScriptTimeout = 90 'reset to default
			session.Timeout = 60 'reset to default
			
			else ' msgCode <> ""
		end if ' msgCode = ""
	end if ' task = create

	dim msgText(1)
	msgText(1) = "Please select the type of records to include in the data file. Combinations of ASI, OASI, Asp-ASI, Asp-OASI, ASI Male 360°, ASI Female 360°, Asp-ASI Male 360°, Asp-ASI Female 360° and the 9999 group can be selected for the data file."

%>
  <tr>
	<td colspan='<%=colSpan%>' align='center'><%	if msgCode <> "" then Response.Write("<font color='#990000'><img src='../images/system/icon_check.gif'>&nbsp;" & msgText(msgCode) & "<br>&nbsp;</font>")%></td>
  </tr>
<%
	if task <> "create" then ' first time to page
		userPrivacy = true ' keep private info from the data file by default
	end if
%>
  <tr>
	<td colspan='<%=colSpan%>' valign='bottom'><font class='fontLarge'>Create a raw data file from inventory data:</font><br><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>This utility creates a comma delimited data file that<br>can be imported into the <b>SPSS</b> program or Microsoft Excel.
	<ul>
<!--jw		<li>Records from groups 900-999 and administrator groups 9000 to 9998 are excluded by default.</li>-->
		<li>Records from administrator groups 9000 to 9998 are excluded by default.</li>
		<li><b>To create a data file using only specific groups, enter the group numbers in the <i>'Include these specific groups only'</i> field. <i>(Use commas to enter multiple groups. Ex: 312,333,314,315.)</i></b></li>
		<li>To create a data file using the entire database leave the 'Include these specific groups only' field blank.</li>
		<!--<li>Change the .asi extension to .txt when saving the new data file.</li>-->
<!--jw		<li>Administrator groups 9000 to 9998 records are always excluded but 900 series and 9999 records can be included by selecting the appropriate checkboxes.</li>-->
		<li>Administrator groups 9000 to 9998 records are always excluded but 9999 records can be included by selecting the appropriate checkboxes.</li>
		<li>Allow several minutes for the complete data file to be created.</li>
		<li>Personal data for participants like ASI ID #'s, name, address, email, etc., is confidential so this information should not be included in raw data files except in special cases.</li>
		<li>Enter 9001 in the 'Include these specific groups only' field and create the data file to generate a file for the Factor Analysis project.</li>
	</ul></td>
  </tr>
</table>
</center></div>

<% if continueWrite=1 then 'continue appending data%>
<form method="post" action="tools_export.asp?task=create&mdRecordCtr=<%=mdRecordCtr%>" id="editForm" name="editForm">
<% else %>
<form method="post" action="tools_export.asp?task=create" id="editForm" name="editForm">
<% end if %>

<% if continueWrite <> 22 then 'done processing%>
<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width="<%=tableWidth%>">

  <tr>
	<td colspan="3" class='fontLarge' style="border-bottom:1px solid #000;">Select the criteria for creating the data file:<br></td>
  </tr>
  <tr>
    <td align="right">&nbsp;</td>
    <td align="right" width="300"><span style="text-decoration:underline;">Assessments to include</span></td>
    <td>&nbsp;</td>
  </tr>
  <tr>
    <td align="right" width="100">&nbsp;</td>
	<td align="right">ASI:&nbsp;</td>
	<td><input type="checkbox" name="ASI" id="labelASI" value="true"<% if ASI then Response.Write(" checked")%>><label for="labelASI">&nbsp;Yes</label></td>
  </tr>
  <tr>
    <td align="right">&nbsp;</td>
	<td align="right"> Asp-ASI:&nbsp;</td>
	<td><input type="checkbox" name="ASPASI" id="labelASPASI" value="true"<% if ASPASI then Response.Write(" checked")%>><label for="labelASPASI">&nbsp;Yes</label></td>
  </tr>
  <tr>
    <td align="right">&nbsp;</td>
	<td align="right" width="200"> ASI Male 360°:&nbsp;</td>
	<td><input type="checkbox" name="ASI360MALE" id="labelASI360MALE" value="true"<% if ASI360MALE then Response.Write(" checked")%>><label for="labelASI360MALE">&nbsp;Yes</label></td>
  </tr>
  <tr>
    <td align="right">&nbsp;</td>
	<td align="right"> Asp-ASI Male 360°:&nbsp;</td>
	<td><input type="checkbox" name="ASPASI360MALE" id="labelASPASI360MALE" value="true"<% if ASPASI360MALE then Response.Write(" checked")%>><label for="labelASPASI360MALE">&nbsp;Yes</label></td>
  </tr>
  <!--jw
  <tr>
	<td align="right">Include 900 (longitudinal study) groups:&nbsp;</td>
	<td><input type="checkbox" name="use900s" value="true"<% if use900s then Response.Write(" checked")%>>&nbsp;Yes</td>
  </tr>
  -->
  <tr>
    <td align="right">&nbsp;</td>
    <td align="right"> OASI:&nbsp;</td>
    <td><input type="checkbox" name="OASI" id="labelOASI" value="true"<% if OASI then Response.Write(" checked")%>>
    <label for="labelOASI"> Yes</label></td>
  </tr>
  <tr>
    <td align="right">&nbsp;</td>
    <td align="right"> Asp-OASI:&nbsp;</td>
    <td><input type="checkbox" name="ASPOASI" id="labelASPOASI" value="true"<% if ASPOASI then Response.Write(" checked")%>>
    <label for="labelASPOASI"> Yes</label></td>
  </tr>
  <tr>
    <td align="right">&nbsp;</td>
    <td align="right"> ASI Female 360°:&nbsp;</td>
    <td><input type="checkbox" name="ASI360FEMALE" id="labelASI360FEMALE" value="true"<% if ASI360FEMALE then Response.Write(" checked")%>>
    <label for="labelASI360FEMALE"> Yes</label></td>
  </tr>
  <tr>
    <td align="right">&nbsp;</td>
    <td align="right"> Asp-ASI Female 360°:&nbsp;</td>
    <td><input type="checkbox" name="ASPASI360FEMALE" id="labelASPASI360FEMALE" value="true"<% if ASPASI360FEMALE then Response.Write(" checked")%>>
    <label for="labelASPASI360FEMALE"> Yes</label></td>
  </tr>
  <tr>
    <td align="right">&nbsp;</td>
    <td align="right"> ASSET Original:&nbsp;</td>
    <td><input type="checkbox" name="ASSETORIGINAL" id="labelASSETORIGINAL" value="true"<% if ASSETORIGINAL then Response.Write(" checked")%>>
    <label for="labelASSETORIGINAL"> Yes</label></td>
  </tr>
  <tr>
    <td align="right">&nbsp;</td>
    <td align="right"> ASSET Position:&nbsp;</td>
    <td><input type="checkbox" name="ASSETPOSITION" id="labelASSETPOSITION" value="true"<% if ASSETPOSITION then Response.Write(" checked")%>>
    <label for="labelASSETPOSITION"> Yes</label></td>
  </tr>
  <tr>
    <td align="right">&nbsp;</td>
    <td align="right"> ASSET Task:&nbsp;</td>
    <td><input type="checkbox" name="ASSETTASK" id="labelASSETTASK" value="true"<% if ASSETTASK then Response.Write(" checked")%>>
    <label for="labelASSETTASK"> Yes</label></td>
  </tr>
  <tr>
    <td>&nbsp;</td>
    <td align="right"> 9999 (web site visitors) group:&nbsp;</td>
    <td><input type="checkbox" name="use9999s" id="labeluse9999s" value="true"<% if use9999s then Response.Write(" checked")%>>
    <label for="labeluse9999s"> Yes</label></td>
  </tr>
  <tr>
    <td align="right">&nbsp;</td>
    <td align="right">&nbsp;</td>
    <td>&nbsp;</td>
  </tr>
  <tr>
    <td align="right">&nbsp;</td>
    <td align="right">Keep personal participant info private:&nbsp;</td>
    <td><input type="checkbox" name="userPrivacy" id="labeluserPrivacy" value="true"<% if userPrivacy then Response.Write(" checked")%>>
    <label for="labeluserPrivacy"> Yes</label></td>
  </tr>
  <tr>
    <td align="right">&nbsp;</td>
    <td align="right">&nbsp;</td>
    <td>&nbsp;</td>
  </tr>
  <tr>
    <td align="right">&nbsp;</td>
	<td align="right">Include these specific groups only:&nbsp;</td>
	<td><input type="text" name="groupCodes" class='editFormTextFormat' value='<%=groupCodes%>'></td>
  </tr>
  <tr>
	<td colspan="3" align='center'>&nbsp;<br><input type='button' class='submit' value="Create The Data File" onClick="send();" id="submitA" name="submitA"></td>
  </tr>
 </table>

</center></div>
<% end if %>

</form>

<!--#include virtual='/ssi/footer_admin.asp'-->
<% if continueWrite=1 then 'continue appending data%>
<script language="javascript">
<!--
send();
//-->
</script>
<% end if %>
</body>
</html>