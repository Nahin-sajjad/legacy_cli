<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/asi_record_display.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "Group Log Entry"
	pageMultiple = "Group Log Entries"
	rCountText = "<!-!> on file."'	<!-!> is replaced on display
	frameName = "log"
	tableWidth = 680
	colSpan = 12

	lowGroup = 1 ' getGroupRange() global vars
	highGroup = 9998
	show9999 = true
	showUnused = true
	call getGroupRange() ' ../ssi/asi_record_display.asp
	if not session("adminAccess") then show9999 = false
	
	pageTitle = "Groups " & lowGroup & " Through " & highGroup
	basePageTitle = "<a href='../kb/menu_log.asp' class='linkHeading'>Group Log:</a>&nbsp;"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
'	+++++	Set up sort for SQL SELECT: ver 2.0 5/1/2005
'	+++++	SortBy may be set by search criteria for SQL SELECT statement setup
	if Request.QueryString("sortBy") <> "" then sortBy = Request.QueryString("sortBy")' check for a sort by re-direct
	if Request.form("sortBy") <> "" then sortBy = Request.form("sortBy") ' check to see if submited thru searchForm first

	lowHigh = Request.form("lowHigh")
	if lowHigh = "" then lowHigh = Request.QueryString("lowHigh") ' check for a sort by re-direct
	if lowHigh = "" then lowHigh = "true"
	select case lowHigh
		case "true"
			sortOrder = "ASC"
		case "false"
			sortOrder = "DESC"
	end select
	
	select case sortBy
		case "groupCode"
			orderBy = " ORDER BY groupCode " & sortOrder
		case "groupName"
			orderBy = " ORDER BY groupName " & sortOrder
		case "dateAdded"
			orderBy = " ORDER BY dateAdded " & sortOrder
		case "dateClosed"
			orderBy = " ORDER BY dateClosed " & sortOrder
		case "dateCollected"
			orderBy = " ORDER BY dateCollected " & sortOrder
'		case "dateUpdated"
'			SQLsearch = " WHERE (groupCode >= 1 AND groupCode <= 9999)"
'			orderBy = " ORDER BY dateUpdated DESC"
'		case "leaderName"
'			orderBy = " ORDER BY leaderName " & sortOrder
		case "ID"
			orderBy = " ORDER BY ID " & sortOrder & ", groupCode"
		case "asiAllowed"
			orderBy = " ORDER BY asiAllowed " & sortOrder
		case "aspAsiAllowed"
			orderBy = " ORDER BY aspAsiAllowed " & sortOrder
		case "asiCount"
			orderBy = " ORDER BY asiCount " & sortOrder
		case "aspAsiCount"
			orderBy = " ORDER BY aspAsiCount " & sortOrder
		case "asiCountM"
			orderBy = " ORDER BY asiCountM " & sortOrder
		case "aspAsiCountM"
			orderBy = " ORDER BY aspAsiCountM " & sortOrder
		case "asiCountF"
			orderBy = " ORDER BY asiCountF " & sortOrder
		'added nonbinary 01172020
		case "asiCountN"
			orderBy = " ORDER BY asiCountN " & sortOrder
		case "aspAsiCountF"
			orderBy = " ORDER BY aspAsiCountF " & sortOrder
		case "asiCountU"
			orderBy = " ORDER BY asiCountU " & sortOrder
		case "aspAsiCountU"
			orderBy = " ORDER BY aspAsiCountU " & sortOrder
		case "oasiCount"
			orderBy = " ORDER BY oasiCount " & sortOrder
		case "aspOasiCount"
			orderBy = " ORDER BY aspOasiCount " & sortOrder
		case "assetCount"
			orderBy = " ORDER BY assetCount " & sortOrder
		case "assetTaskCount"
			orderBy = " ORDER BY assetTaskCount " & sortOrder
		case "assetPosCount"
			orderBy = " ORDER BY assetPosCount " & sortOrder
		case else
			orderBy = " ORDER BY groupCode DESC"
	end select	

	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	pageInfoNewHtml = "<a href='" & frameName & "_edit.asp?logID=0' class='linkMed' target='main'><img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18' border='0'>&nbsp;Add a new " & pageSingle & "</a>"

%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle1a' width='<%=tableWidth%>' cellpadding='0' cellspacing='0'>
  <tr class='heading1'>
	<td width='<%=tableWidth-100%>' colspan='<%=colSpan-1%>'><img src='../images/spacer.gif' width='<%=tableWidth-100%>' height='1'></td>
	<td width='100'><img src='../images/spacer.gif' width='20' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='fontMed' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr>
  <tr>
	<td colspan="<%=colSpan%>"><%=pageInfoNewHtml%></td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>"><img src='../images/spacer.gif' width="10" height='10'></td>
  </tr>
</table>
</center></div>

<%
'	tableWidth = 680
'	colspan = 12
	
	call setUpLogTable(tableWidth,colSpan)' ../ssi/asi_record_display.asp
	call setUpLogHeadings(tableWidth,colSpan,"log_display_printable","")' ../ssi/asi_record_display.asp
	
	sqlSelect = "SELECT info.ID, info.logID, info.activeRecord, info.groupCode, info.groupName, info.groupTypeID, info.dateAdded, info.dateCollected, info.dateClosed, info.asiAllowed, info.oasiAllowed, info.assetAllowed, info.assetTaskAllowed, info.assetPosAllowed, info.aspAsiAllowed, info.aspOasiAllowed, info.resultsAccess, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountN, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.aspAsiCount, infoInfo.aspAsiCountM, infoInfo.aspAsiCountF, infoInfo.aspAsiCountU, infoInfo.aspOasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID "
	
	SQLsearch = " WHERE ((groupCode >= " & lowGroup & ") AND (groupCode <= " & highGroup & "))"
	if show9999 then SQLsearch = " WHERE (((groupCode >= " & lowGroup & ") AND (groupCode <= " & highGroup & ")) OR groupCode=9999)"
	if not showUnused then SQLsearch = " WHERE ((groupCode >= " & lowGroup & ") AND (groupCode <= " & highGroup & ") AND (groupName <> 'UNUSED NUMBER'))"
	if not showUnused and show9999 then SQLsearch = " WHERE ((((groupCode >= " & lowGroup & ") AND (groupCode <= " & highGroup & ")) OR groupCode=9999) AND (groupName <> 'UNUSED NUMBER'))"
	
	SQL = sqlSelect & SQLsearch & " AND activeRecord=1 " & orderBy
'	Response.Write("<br>SQL=" & SQL )
'	Response.Flush
	
	rCountText = " <!-!>" & yearFilterText & " on file."
	allRecords = true
	rsDB.CursorLocation = 3		
	rsDB.Open SQL, logConn,1,1
	
	call displayLogData(tableWidth,colSpan,"log_display_printable","")' ../ssi/asi_record_display.asp
	
	rsDB.Close
	set rsDB = Nothing
%>

</table>
</center></div>

<form method='post' action='<%=frameName%>_display_printable.asp?search=yes' id='searchForm' name='searchForm'>
  <input type='hidden' name='sortBy' value='<%=sortBy%>'>
  <input type='hidden' name='lowHigh' value='<%=lowHigh%>'>
  <input type='hidden' name='searchText' value='<%=session("searchText")%>'>
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->
	  
</body>
</html>