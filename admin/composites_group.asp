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
	pageSingle = "Group Composite"
	pageMultiple = "Group Composites"
	frameName = "composites_group"
	tableWidth = 600
	colspan = 2

	pageTitle = "Group Composites"
	basePageTitle = "<a href='../kb/menu_composites.asp' class='linkHeading'>Composites:</a>&nbsp;"
	
	Set rsDB = Server.CreateObject("ADODB.Recordset")
	
'	+++++	Set up record count text
'	if lcase(session("compositeYear")) <> "all" then
'		yearFilter = " AND (dateAdded >= #1/1/" & session("compositeYear") & "# AND dateAdded <= #12/31/" & session("compositeYear") & "#)"
'		yearFilter = " AND (dateUpdated >= #1/1/" & session("compositeYear") & "# AND dateUpdated <= #12/31/" & session("compositeYear") & "#)"
'		yearFilterText = " from the year " & session("compositeYear")
'		else
			yearFilterText = " from all years"
'	end if
	
	allRecords = true
	rCountText = "<!-!>" & yearFilterText & " on file."
	
'	+++++	Set up sort for SQL SELECT: ver 2.0 5/1/2005
'	+++++	SortBy may be set by search criteria for SQL SELECT statement setup
	if Request.QueryString("sortBy") <> "" then sortBy = Request.QueryString("sortBy")' check for a sort by re-direct
	if Request.form("sortBy") <> "" then sortBy = Request.form("sortBy") ' check to see if submited thru searchForm first

	lowHigh = Request.form("lowHigh")
	if lowHigh = "" then lowHigh = Request.QueryString("lowHigh")' check for a sort by re-direct
	if lowHigh = "" then lowHigh = "true"
	select case lowHigh
		case "true"
			sortOrder = "ASC"
		case "false"
			sortOrder = "DESC"
	end select
	
	select case sortBy
		case "ID"
			orderBy = " ORDER BY composites.compositeID " & sortOrder
		case "dateAdded"
			orderBy = " ORDER BY dateAdded " & sortOrder
		case "title"
			orderBy = " ORDER BY groupCode " & sortOrder
		case "comCount"
			orderBy = " ORDER BY comCount " & sortOrder
		case "avgAge"
			orderBy = " ORDER BY avgAge " & sortOrder
		case "avgEdu"
			orderBy = " ORDER BY avgEdu " & sortOrder
		case "cMean"
			orderBy = " ORDER BY cMean " & sortOrder
		case "intrinsic"
			orderBy = " ORDER BY style1 " & sortOrder
		case "competitive"
			orderBy = " ORDER BY style2 " & sortOrder
		case "power"
			orderBy = " ORDER BY style3 " & sortOrder
		case "personal"
			orderBy = " ORDER BY style4 " & sortOrder
		case "social"
			orderBy = " ORDER BY style5 " & sortOrder
		case "entrusting"
			orderBy = " ORDER BY style6 " & sortOrder
		case "collaborative"
			orderBy = " ORDER BY style7 " & sortOrder
		case "contributory"
			orderBy = " ORDER BY style8 " & sortOrder
		case "vicarious"
			orderBy = " ORDER BY style9 " & sortOrder
		case else
			orderBy = " ORDER BY groupCode DESC, lblVersion DESC"	
	end select
	
'	++++++	Items per page system
	if isNumeric(Request.QueryString("pageNum")) and Request.QueryString("pageNum") <> "" then
		pageNum = cInt(Request.QueryString("pageNum"))
		else
			pageNum = 1
	end if
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	pageInfoNewHtml = "<a href='composites_db_edit.asp?compositeID=0' class='linkMed'><img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18' border='0'>&nbsp;Add a new Database Composite</a>"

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
    <td colspan='<%=colSpan%>'><%=pageInfoNewHtml%></td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>"><img src='../images/spacer.gif' width="10" height='10'></td>
  </tr>
</table>
</center></div>
<%	
	tableWidth = 640
	colspan = 17
	
	call addStyleSortMap() ' ssi/asi_record_display.asp
%>
<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
<%
	call setUpCompositeTable(tableWidth,colSpan)' ../ssi/asi_record_display.asp
	
'	++++++++ Display group composites
	SQL = "SELECT composites.compositeID, composites.dateAdded, composites.groupCode, composites.lblVersion, composites.title, composites.comCount, composites.avgAge, composites.avgEdu, composites.cMean, composites.style1, composites.style2, composites.style3, composites.style4, composites.style5, composites.style6, composites.style7, composites.style8, composites.style9 FROM composites WHERE (composites.lblVersion='13G' OR composites.lblVersion='13GO' OR composites.lblVersion='13M' OR composites.lblVersion='13MO' OR composites.lblVersion='13F' OR composites.lblVersion='13FO' OR composites.lblVersion='13C')"
	if not session("adminAccess") then SQL = SQL & " AND groupCode=" & session("groupCode")
	SQL = SQL & orderBy
'	Response.Write("<br>SQL=" & SQL )
	rCount = 0
	rsDB.CursorLocation = 3
	rsDB.Open SQL, comConn,1,1
	if not rsDB.BOF AND not rsDB.EOF then 'record(s) found
		rCount = rsDB.recordcount
'		++++++	Items per page display
		if rCount > session("recordsPerPage") then rsDB.Move(((pageNum-1) * session("recordsPerPage")))' position cursor
		
		call setUpCompositeHeadings(tableWidth,colSpan)' ../ssi/asi_record_display.asp
	
	'	call hr() ' functions_records_display
		oldGroupCode = rsDB("groupCode")
		rowFormat = "tableFont"
		Do While Not rsDB.EOF		
			compositeID = rsDB("compositeID")
			comLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & compositeID & "C' class='linkSmall'>" & compositeID & "C</a>"
			dateAdded =  setDate(rsDB("dateAdded"))
			groupCode = rsDB("groupCode")
			lblVersion = rsDB("lblVersion")
			title = rsDB("title")
			
			htmlInfo = "(" & lblVersion & ") "
			if lblVersion = "13C" then htmlInfo = htmlInfo & title
			if not isNull(groupCode) and groupCode <> "" then htmlInfo = "Group <a href='groups_display.asp?groupCode=" & groupCode & "' class='linkSmall'>" & groupCode & "</a> " & htmlInfo
		
			comCount = rsDB("comCount")
			
			avgAge = rsDB("avgAge")
			if not isNumeric(avgAge) then avgAge = 0
			avgEdu = rsDB("avgEdu")
			if not isNumeric(avgEdu) then avgEdu = 0
			cMean = rsDB("cMean")
			if not isNumeric(cMean) then cMean = 0
			
			graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & compositeID & "C'><img src='../images/system/icon_system_composites_group.gif' width='18' height='18' border='0'></a>"
	
			if oldGroupCode <> groupCode then
				oldGroupCode = groupCode
				call hr()
			end if
			
			Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
			Response.Write("  <td align='right' class='fontSmall'>" & comLink & "&nbsp;</td>" & chr(10))
			Response.Write("  <td align='right' class='fontSmall'>" & dateAdded & "&nbsp;&nbsp;</td>" & chr(10))
			Response.Write("  <td align='left' class='fontSmall'>&nbsp;" & htmlInfo & "</td>" & chr(10))
			Response.Write("  <td align='right' class='fontSmall'>" & comCount & "&nbsp;</td>" & chr(10))
			Response.Write("  <td align='center' class='fontSmall'>" & formatNumber(avgAge,1) & "</td>" & chr(10))
			Response.Write("  <td align='center' class='fontSmall'>" & formatNumber(avgEdu,1) & "</td>" & chr(10))
			Response.Write("  <td align='center' class='fontSmall'>" & formatNumber(cMean,2) & "</td>" & chr(10))
			for count = 1 to 9
				styleScore = rsDB("style" & count)
				if not isNumeric(styleScore) then styleScore = 0
				Response.Write("  <td align='center' class='fontSmall'>" & formatNumber(styleScore,1) & "</td>" & chr(10))' Styles
			next
			Response.Write("  <td align='center'>" & graphLink & "</td>" & chr(10))' print
			Response.Write("</tr>" & chr(10))
			
			if rowFormat = "tableFont" then
				rowFormat = "tableFont2"
				else
					rowFormat = "tableFont"
			end if
			
			itemCount = itemCount + 1
			if itemCount => session("recordsPerPage") then exit do
						
			rsDB.MoveNext
  		Loop
	end if
	rsDB.Close
	set rsDB = Nothing
%>

</table>
</center></div>

<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
<%
	colSpan = 1
	call hr() ' functions_records_display
	call showRecordCount(rCount,pageSingle,pageMultiple,rCountText,allRecords,frameName) ' ../ssi/functions_record_display.asp  6/11/2002
	
'	++++++	Items per page display
	if rCount > session("recordsPerPage") then
		call showPages(rCount,session("recordsPerPage"),pageNum,frameName) ' ../ssi/functions_record_display.asp
	end if
%>
  <tr>
	<td align='right'>&nbsp;<a href="javascript:deleteSelected();" onMouseOver="sendHov();" onMouseOut="sendOut();"><img src='../images/spacer.gif' name="delSelected" width="100" height="22" border='0'></a></td>
  </tr>
		
  </form>

<form method="post" action="<%=frameName%>.asp?search=yes" id="searchForm" name="searchForm">
  <input type="hidden" name="sortBy" value="<%=sortBy%>">
  <input type="hidden" name="lowHigh" value="<%=lowHigh%>">
</form>

</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->
	  
</body>
</html>