<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from reliefintheworld.com

	Response.Buffer = true
'	session("memberAccess") = true
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_spss.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->
<%
	
	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	groupCode = session("memberGroupCode") ' default must be set
	
	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")
	
	autoCreate = false ' use true for testing
	select case task
		case "auto"
			autoCreate = true
			if Request.QueryString("gc") <> "" and isNumeric(Request.QueryString("gc")) then groupCode = Request.QueryString("gc")
	
		case else ' verify admin or member logged in
'			if not session("passAccess") and not session("memberAccess")then Response.Redirect("account_login.asp?task=logout")
'			if not session("passAccess") and (not session("memberAccess") or session("accountType") <> 2 )then Response.Redirect("account_login.asp?task=logout")
			if not session("passAccess") then
				if not session("memberAccess") then response.Redirect("account_login.asp?task=logout")
				if session("memberAccess") and session("accountType") <> 2 then response.Redirect("account_login.asp?task=logout")
			end if
	end select
	
	if groupCode = "" or not isNumeric(groupCode) then Response.Redirect("group_menu.asp?msgCode=2")
'	if not session("memberAccess") then Response.Redirect("account_login.asp?task=logout")

'	+++++	Validate group leader clearance

	
'	+++++	Define page vars
	frameName = "group_spss"
	extraWidth = 10
	tableWidth = 680 - extraWidth
	colSpan = 2
	
	pageTitle = "Export Instrument Data to a Data File"
	basePageTitle = "<a href='account.asp' class='linkHeading'>ASI Certified Practitioners' Resource Center:</a>&nbsp;"
	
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
		
'	if task = "create" then
	
	includeASI = checkNull(Request.QueryString("includeASI"),"t/f")
	if includeASI then
		lblSQL = "((contact.lblVersion='13R') AND inventory_values.q1 IS NOT NULL)"
		fileEx = "_ASI"
	end if
	
	includeOASI = checkNull(Request.QueryString("includeOASI"),"t/f")
	if includeOASI then
		lblSQL = "((contact.lblVersion='13O') AND inventory_values.q1 IS NOT NULL)"
		fileEx = "_OASI"
	end if
	
	includeBoth = checkNull(Request.QueryString("includeBoth"),"t/f")
	if includeBoth then
		lblSQL = "(((contact.lblVersion='13O') OR (contact.lblVersion='13R')) AND inventory_values.q1 IS NOT NULL)"
		fileEx = "_ASI_OASI"
	end if

	selectSQL = "SELECT contact.*, userInfo.*, demog.*, inventory_values.*"
	fromSQL = " FROM ((contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN inventory_values ON contact.ID = inventory_values.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID"
	
'	msgCode = Request.QueryString("msgCode")
'	if not includeASI and not includeOASI and not includeBoth then Response.Redirect("group_menu.asp?msgCode=3")' = "1" ' display error mesage
	
'	select case msgCode
'		case "1"
'			msgText = "The shopping cart has been cleared <font color='#009900'>successfully</font>.<br>&nbsp;"
'	end select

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
		
		return true;		
		} // validate
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 280px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body>

<!--#include virtual='/ssi/banner_cprc.asp'-->

<div align='center'><center>
<table class='tableStyle1i' width='<%=tableWidth+extraWidth%>' cellpadding='0' cellspacing='0'>
  <tr>
    <td align='left' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<form method="post" action="<%=frameName%>.asp" name="editForm" id="editForm">
<input type="hidden" name="task" value="close">

<div align="center"><center>
<table class="tableStyle2i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
  <tr>
	<td width="<%=tableWidth%>"><img src='../images/spacer.gif' width="<%=tableWidth%>" height="1"></td>
  </tr>
<%
	if not includeASI and not includeOASI and not includeBoth then ' first time to page ' Response.Redirect("group_menu.asp?msgCode=3")' = "1" ' display error mesage
%>	
	  <tr>
		<td colspan='<%=colSpan%>'>SPSS is a data mining and predictive analysis tool.  Data from the ASI can be exported and then used with the SPSS program.  (SPSS>Import Data)</td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'>This utility will create a comma delimited raw data file that can be imported into the <b>SPSS</b> program or Microsoft Excel.</td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'>The raw data file is a regular text (.txt) file but given the .asi extension to identify it.</td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
	  </tr>
<%	
		else ' create spss file
			userPrivacy = true ' default
			rsDB.Open "SELECT info.userPrivacy FROM info WHERE groupCode=" & groupCode, logConn,1,1
			if not rsDB.BOF and not rsDB.EOF then userPrivacy = rsDB("userPrivacy")
			rsDB.close
			
			Response.Write("<tr><td colspan='" & colSpan & "' align='center' class='fontHeading'><img src='../images/spacer.gif' width='10' height='10'><br>Processing....<br><img src='../images/spacer.gif' width='10' height='10'></td></tr>")
			Response.Flush

			server.ScriptTimeout = 1200' 10 minutes
			groupCodes = groupCode ' used in makeDatafile()
					
			theGroups = "(contact.groupCode=" & int(groupCode) & ")"
			datafileName = "spss_group_" & groupCode & fileEx & ".asi"
			fromGroups = "from group " & groupCode
		'	Response.Write("theGroups=" & theGroups)

			whereSQL = " WHERE " & lblSQL & " AND (" & theGroups & ") AND activeRecord=true"
			SQL = selectSQL & fromSQL & whereSQL & " ORDER BY lastName"'contact.ID"

			call makeDatafile (SQL,datafileName,userPrivacy) ' functions_spss

			server.ScriptTimeout = 90' reset to default
%>
			<tr>
				<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
			</tr>
<%
	end if
%>
  <tr>
	<td valign='top' colspan='<%=colSpan%>'><font class="fontLarge"><b>SPSS</b></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer_h1.gif' width='<%=tableWidth%>' height='2'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/system/icon_system_tools.gif' width="18" height="18"><img src='../images/system/icon_system_asi.gif' width="18" height="18"><img src='../images/spacer.gif' width="18" height="18">&nbsp;<a href="group_export.asp?includeAsi=true" class="linkMed">Create a raw data file with ASI data to import into SPSS for group <%=session("memberGroupCode")%></a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/system/icon_system_tools.gif' width="18" height="18"><img src='../images/system/icon_system_oasi.gif' width="18" height="18"><img src='../images/spacer.gif' width="18" height="18">&nbsp;<a href="group_export.asp?includeOasi=true" class="linkMed">Create a raw data file with OASI data to import into SPSS for group <%=session("memberGroupCode")%></a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/system/icon_system_tools.gif' width="18" height="18"><img src='../images/system/icon_system_asi.gif' width="18" height="18"><img src='../images/system/icon_system_oasi.gif' width="18" height="18">&nbsp;<a href="group_export.asp?includeBoth=true" class="linkMed">Create a raw data file with both ASI & OASI data to import into SPSS for group <%=session("memberGroupCode")%></a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><a href="../kb/" class="linkMed"><img src="../images/icon_spss.gif" width="18" height="18" border='0'></a>&nbsp;ASI SPSS template .sav file (SPSS Header)<br><font class='fontSmall'>**We need help with this. Please contact us if you are interested in helping to create this new ASI SPSS template.</font></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><a href="../kb/spss_blank_asi_template.sav" class="linkMed"><img src="../images/icon_spss.gif" width="18" height="18" border='0'>&nbsp;<b>OLD</b> ASI SPSS template .sav file (SPSS Header)</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><a href="http://www.spss.com" target='_blank' class="linkMed"><img src='../images/icon_spss.gif' width="18" height="18" border='0'>&nbsp;SPSS.com</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><a href="../kb/codes.asp?task=spss" class="linkMed"><img src='../images/system/icon_system_home.gif' width="18" height="18" border='0'>&nbsp;View data file column and code chart</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><a href="../kb/codes.asp?task=spss&ver=o" class="linkMed"><img src='../images/system/icon_system_home.gif' width="18" height="18" border='0'>&nbsp;View <b>OLD</b> data file column and code chart</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><a href="../kb/codes.asp?task=codebook" class="linkMed"><img src="../images/system/icon_system_home.gif" width="18" height="18" border='0'>&nbsp;View Data File Code Book</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><a href="../kb/codes.asp?task=oldcodebook" class="linkMed"><img src="../images/system/icon_system_home.gif" width="18" height="18" border='0'>&nbsp;View <b>OLD</b> Data File Code Book</a></td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>

</form>

<!--#include virtual='/ssi/footer.asp'-->

<img src='../images/spacer.gif' width='1' height='400'>

</body>
</html>