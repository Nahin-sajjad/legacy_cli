<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	Server.ScriptTimeout=300 'this table can take a while to load
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/asi_record_display3.asp'-->

	<!--#include virtual='/ssi/functions_record_display.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->
	<!-- getAccountName -->

<%
'	+++++	Define page vars
	pageSingle = "Group Log Entry"
	pageMultiple = "Group Log Entries"
	rCountText = "<!-!> on file." '	<!-!> is replaced on display
	frameName = "log_display_content"
	tableWidth = 800
	colSpan = 15

	lowGroup = 1 ' getGroupRange() global vars
	highGroup = 9998
	show9999 = true
	showUnused = true
	call getGroupRange() ' ../ssi/asi_record_display.asp
	if not session("adminAccess") then show9999 = false
	
	pageTitle = "Groups " & lowGroup & " Through " & highGroup
	basePageTitle = "<a href='../kb/menu_log.asp' class='linkHeading'>Group Log:</a>&nbsp;"
		
	set rsDB = Server.CreateObject("ADODB.Recordset")

'	See if a new range of groups to display has been entered
	if Request.Form("task") = "newRange" or Request.querystring("task") = "newRange" then
		
		if Request.Form("lowGroup") <> "" then tempLowGroup = Request.Form("lowGroup")
		if Request.Form("highGroup") <> "" then tempHighGroup = Request.Form("highGroup")

		if Request.querystring("lowGroup") <> "" then tempLowGroup = Request.querystring("lowGroup")
		if Request.querystring("highGroup") <> "" then tempHighGroup = Request.querystring("highGroup")

		
		if (not isNumeric(tempLowGroup)) or (tempLowGroup < 1 or tempLowGroup > 9999 ) then tempLowGroup = lowGroup
		if not isNumeric(tempLowGroup) then tempLowGroup = 1
		
		if (not isNumeric(tempHighGroup)) or (tempHighGroup < 1 or tempHighGroup > 9999 ) then tempHighGroup = highGroup
		if not isNumeric(tempHighGroup) then tempHighGroup = 9998
		
		lowGroup = cInt(tempLowGroup) ' re-assign
		highGroup = cInt(tempHighGroup)
		
		if highGroup < lowGroup then ' switch around range
			lowGroup = cInt(tempHighGroup)
			highGroup = cInt(tempLowGroup)
		end if
		
		SQL = "UPDATE admin.settings SET lowGroup=" & lowGroup & ", highGroup=" & highGroup & " WHERE ID = " & session("adminID")
		rsDB.Open SQL, adminConn , 0,1
	end if ' newRange

'	+++++	Set up record count text
	if lcase(session("logYear")) <> "all" then
		yearFilter = " AND (lblDate >= '" & session("logYear") &"-01-01' AND lblDate <= '" & session("logYear") & "-12-31')"
'		yearFilter = " AND (dateUpdated >= #1/1/" & session("logYear") & "# AND dateUpdated <= #12/31/" & session("logYear") & "#)"
		yearFilterText = " from the year " & session("logYear")
		else
			yearFilterText = " from all years"
	end if
	
'	+++++	Determine search state
	select case Request.QueryString("search")
		case "yes"
			Session("searchField") = Request.Form("searchField") ' look for form field first
			Session("searchText") = Request.Form("searchText") ' look for form field first
			if Request.QueryString("searchField") <> "" then Session("searchField") = Request.QueryString("searchField")
			if Request.QueryString("searchText") <> "" then Session("searchText") = Request.QueryString("searchText")
		case "hold"
			Session("searchField") = Session("searchField")
			Session("searchText") = Session("searchText")
		case else
			Session("searchField") = ""
			Session("searchText") = ""
	end select
	
	session("searchText") = trim(replace(Session("searchText"),chr(34),"")) ' remove " from SQL statement
	
	if Session("searchText") <> "" and isNumeric(Session("searchText")) and Session("searchField") <> "year" and Session("searchField") <> "ID" then
		if Session("searchField") <> "groupCode" then Session("searchField") = "logID"
	end if
	
'	+++++	Set up search criteria for SQL SELECT statement
	select case Session("searchField")
	
		case "ID" ' account.ID
			if Session("searchText") = "" or not isNumeric(Session("searchText")) then Session("searchText") = -1
			SQLsearch = " WHERE ID=" & Session("searchText") ' AND asiAllowed=true"
			rCountText = "<!-!> from Group Leader " & getAccountName(Session("searchText")) & " on file."
			IDSearch = " selected"
	
		case "groupCode"
	'		SQLsearch = " WHERE groupCode LIKE ""%" & Session("searchText") & "%"""' AND asiAllowed=true"
			SQLsearch = " WHERE groupCode=" & Session("searchText") ' AND asiAllowed=true"
			rCountText = "<!-!> with '" & Session("searchText") & "' in the group code on file."
			groupCodeSearch = " selected"
	
		case "groupName"
			if inStr(Session("searchText")," ") > 1 then
				firstName = left(Session("searchText"),inStr(Session("searchText")," ")-1)
				lastName = mid(Session("searchText"),inStr(Session("searchText")," ")+1)
				SQLsearch = " WHERE (groupName LIKE ""%" & firstName & "%"" OR groupName LIKE ""%" & lastName & "%"")"
				else
					SQLsearch = " WHERE (groupName LIKE ""%" & Session("searchText") & "%"" OR groupName LIKE ""%" & Session("searchText") & "%"" OR groupCode LIKE ""%" & Session("searchText") & "%"")" ' AND asiAllowed=true"
			end if
			rCountText = "<!-!> with '" & Session("searchText") & "' in the group name on file."
			groupNameSearch = " selected"
			sortBy = "groupCode"
			
	'	case "leaderName"
	'		SQLsearch = " WHERE leaderName LIKE ""%" & Session("searchText") & "%"" "
	'		rCountText = "<!-!> with '" & Session("searchText") & "' in the Certified Practitioner's name on file."
	'		leaderNameSearch = " selected"
	'		sortBy = "groupCode"
	
		case "groupTypeID2" ' 360 feedback groups
			SQLsearch = " WHERE info.groupTypeID=2"
			rCountText = "<!-!> for Focus Study Groups on file."
			groupTypeID2Search = " selected"
	'		sortBy = "asiAllowed"
			Session("searchText") = " " ' trick system to display results
	
		case "asiAllowed"
			SQLsearch = " WHERE info.asiAllowed=1"
			rCountText = "<!-!> that are allowed to use ASI online on file."
			asiAllowedSearch = " selected"
			sortBy = "asiAllowed"
			Session("searchText") = " " ' trick system to display results
			
		case "oasiAllowed"
			SQLsearch = " WHERE info.oasiAllowed=1"
			rCountText = "<!-!> that are allowed to use OASI online on file."
			oasiAllowedSearch = " selected"
			sortBy = "oasiAllowed"
			Session("searchText") = " " ' trick system to display results
			
		case "assetAllowed"
			SQLsearch = " WHERE info.assetAllowed=1"
			rCountText = "<!-!> that are allowed to use ASSET online on file."
			assetAllowedSearch = " selected"
			sortBy = "assetAllowed"
			Session("searchText") = " " ' trick system to display results
			
		case "resultsAccess"
			SQLsearch = " WHERE info.resultsAccess=1"
			rCountText = "<!-!> that allow results to be printed on file."
			resultsAccessSearch = " selected"
			sortBy = "resultsAccess"
			Session("searchText") = " " ' trick system to display results
			
		case "dateAdded"
			if isDate(Session("searchText")) then
				SQLsearch = " WHERE dateAdded='" & formatDate(Session("searchText")) & "'"
				rCountText = "<!-!> added '" & Session("searchText") & "' on file."
				else
					SQLsearch = " WHERE logID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Please enter a proper date in the format month/day/year."
			end if	
			dateAddedSearch = " selected"
			
		case "year"
			if isNumeric(Session("searchText")) then
				startDate = formatDate(dateSerial(Session("searchText"),1,1))
				endDate = formatDate(dateSerial(Session("searchText"),12,31))
				SQLsearch = " WHERE ( dateAdded BETWEEN '" & startDate & "' AND '" & endDate & "')"
				rCountText = "<!-!> added in the year " & Session("searchText") & " on file."
				else
					SQLsearch = " WHERE logID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Enter a numeric year."
			end if	
			yearSearch = " selected"
			
		case "monthYear"
			if instr(Session("searchText"),"/") > 0 then
				theMonth = left(Session("searchText"),inStr(Session("searchText"),"/")-1)
				theYear = mid(Session("searchText"),inStrRev(Session("searchText"),"/")+1)
				if isNumeric(theMonth) and isNumeric(theYear) then
					startDate = formatDate(dateSerial(theYear,theMonth,1))
					endDate = formatDate(dateSerial(theYear,theMonth+1,1-1))
					SQLsearch = " WHERE ( dateAdded BETWEEN '" & startDate & "' AND '" & endDate & "')"
					rCountText = "<!-!> added in " & monthName(theMonth) & " of " & theYear & " on file."
					else
						badSearch = true
				end if
				else
					badSearch = true
			end if
			if badSearch then
				SQLsearch = " WHERE logID=0"
				rCountText = "Error searching for '" & Session("searchText") & "'.  Enter a proper month/year as: 1/2001"
			end if			
			monthYearSearch = " selected"
			
		case "activeRecord"
			SQLsearch = " WHERE info.activeRecord=true" & yearFilter
			rCountText = "<!-!> set as active" & yearFilterText & " on file."
			Session("searchText") = " " ' trick system to display results
			activeRecordSearch = " selected"
		
		case "inActiveRecord"
			SQLsearch = " WHERE info.activeRecord=false"
			rCountText = "<!-!> marked as in-active from all years on file."
			Session("searchText") = " " ' trick system to display results
			inActiveRecordSearch = " selected"
			
		case "openGroups"
			SQLsearch = " WHERE info.dateClosed IS NULL AND (groupCode < 9700 OR groupCode=9999)" ' do not include admin groups
			rCountText = "<!-!> that are open on file."
			openGroupsSearch = " selected"
			sortBy = "groupCode"
			Session("searchText") = " " ' trick system to display results
			
		case "closedGroups"
			SQLsearch = " WHERE info.dateClosed IS NOT NULL" ' do not include admin groups
			rCountText = "<!-!> that have been closed on file."
			closedGroupsSearch = " selected"
			'sortBy = "groupCode"
			sortBy = "dateClosed"
			Session("searchText") = " " ' trick system to display results
			
		case "closedGroupsRecent"
			SQLsearch = " WHERE info.dateClosed IS NOT NULL AND dateClosed>'" & formatdate(date()-90) & "'" ' do not include admin groups
			rCountText = "<!-!> that have been closed in the last 90 days on file."
			closedGroupsRecentSearch = " selected"
			'sortBy = "groupCode"
			sortBy = "dateClosed"
			Session("searchText") = " " ' trick system to display results
			
		case "adminGroups"
			SQLsearch = " WHERE (groupCode > 8999 AND groupCode<9999)"
			rCountText = "<!-!> adminstrative groups on file."
			adminGroupsSearch = " selected"
			sortBy = "groupCode"
			Session("searchText") = " " ' trick system to display results
			
		case else			
			SQLsearch = " WHERE ((groupCode >= " & lowGroup & ") AND (groupCode <= " & highGroup & "))"
			if show9999 then SQLsearch = " WHERE (((groupCode >= " & lowGroup & ") AND (groupCode <= " & highGroup & ")) OR groupCode=9999)"
			if not showUnused then SQLsearch = " WHERE ((groupCode >= " & lowGroup & ") AND (groupCode <= " & highGroup & ") AND (groupName <> 'UNUSED NUMBER'))"
			if not showUnused and show9999 then SQLsearch = " WHERE ((((groupCode >= " & lowGroup & ") AND (groupCode <= " & highGroup & ")) OR groupCode=9999) AND (groupName <> 'UNUSED NUMBER'))"
		
			rCountText = " <!-!>" & yearFilterText & " on file."
			allRecords = true
	end select
	
	if not allRecords and Session("searchText") = "" then SQLsearch = " WHERE groupCode>0"
	
'	+++++	Set up sort for SQL SELECT: ver 2.0 5/1/2005
'	+++++	SortBy may be set by search criteria for SQL SELECT statement setup
	if sortBy <> "" then
		if Request.QueryString("sortBy") <> "" then sortBy = Request.QueryString("sortBy")' check for a sort by re-direct
		if Request.form("sortBy") <> "" then sortBy = Request.form("sortBy") ' check to see if submited thru searchForm first
	end if
	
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
			'orderBy = " ORDER BY dateClosed " & sortOrder
			orderBy = " ORDER BY dateClosed DESC"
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
	
'	+++++	Prepare status message if needed
	select case Request.QueryString("msgCode")
		case "0"			
			msgText = "The logID# for that " & pageSingle & " is OK but the database record could not be found.<br>Please " & application("webmasterLink") & " and report this issue to the webmaster. <font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "1"
			msgText = "The logID# for that " & pageSingle & " could not be determined.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "2"
			msgText = "The " & pageSingle & " has been updated <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "3"
			msgText = "The new " & pageSingle & " has been added to the database <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "4"
			delText = Request.QueryString("delCount") & " " & pageMultiple & " have"
			if Request.QueryString("delCount") = "1" then delText = "1 " & pageSingle & " has"
			msgText = delText & " been de-activated <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "5"' special
			msgText = "<font color='#990000'>You are only allowed to access group " & session("groupCode") & " data.</font><br>Please contact an ASI administrator if you believe there is a problem.<br>&nbsp;"
		case "6"
			msgText = "There are records using this group code. <font color='#990000'>No actions were completed.</font><br>Please edit the records one by one and move them into a new group then<br>come back and delete the group log account.<br>You may also <a href='groups_display.asp?groupCode=" & Request.QueryString("eCodeInfo") & "' class='linkMed' target='main'>view group " & Request.QueryString("eCodeInfo") & "</a> and delete the records.<br>&nbsp;"
		case "7" ' only webmaster can delete log entries
			msgText = "<font color='#990000'>Deleting log entries is not allowed.</font><br>Please contact an ASI administrator if you believe there is a problem.<br>&nbsp;"
		case "8" ' group log entry de-activated
			msgText = "<font color='#990000'>The group log entry " & Request.QueryString("eCodeInfo") & " is already set as in-active.</font><br>Please contact the ASI webmaster if you believe there is a problem.<br>&nbsp;"
		case "9" ' log_edit.asp
			msgText = "No valid logID or Group Code could be determined.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "10" ' log_edit.asp / groups_display.asp
			msgText = "<font color='#990000'>Error</font><br>No group is assigned to that Group Code.<br>&nbsp;" ' <font color='#990000'>No actions were completed.</font><br>
		case "11" ' log_edit.asp
			msgText = "No group exists for the logID# (Group leader account ID) that was supplied.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
	'	case "12" ' log_edit.asp
	'		msgText = "A Group Leader must be assigned to this Log Entry.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "13" ' log_update
			msgText = "The group request was converted into a " & pageSingle & " <font color='#009900'>successfully</font>.<br>&nbsp;"
		case else
			msgText = ""
	end select
	
'	reload page so the group range is updated
	onLoad = " onLoad=" & chr(34) & "parent.logBanner.location.href='log_display_banner.asp';" & chr(34)

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<!-- banner.asp not used for this framed page : Set css -->

<style>
	.searchTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 120px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.selectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 180px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 40px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>
</head>

<body <%=onLoad%> leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>
<%
  	call setUpLogTable(tableWidth,colSpan)' ../ssi/asi_record_display.asp
	
	call displayMsg(msgText) ' ssi/functions_record_display.asp

	sqlSelect = "SELECT info.ID, info.logID, info.activeRecord, info.groupCode, info.groupName, info.groupTypeID, info.dateAdded, info.dateCollected, info.dateClosed, info.asiAllowed, info.oasiAllowed, info.assetAllowed, info.assetTaskAllowed, info.assetPosAllowed, info.aspAsiAllowed, info.aspOasiAllowed, info.resultsAccess, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountN, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.aspAsiCount, infoInfo.aspAsiCountM, infoInfo.aspAsiCountF, infoInfo.aspAsiCountU, infoInfo.aspOasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID "
'	SQL = sqlSelect & SQLsearch & " AND activeRecord=true " & orderBy
	SQL = sqlSelect & SQLsearch & orderBy
'	Response.Write("<br>SQL=" & SQL )
'	Response.Flush
	rsDB.CursorLocation = 3
	rsDB.Open SQL, logConn,1,1

	call setUpLogHeadings2(tableWidth,colSpan,"log_display_content","logContent")' ../ssi/asi_record_display.asp

	call displayLogData2(tableWidth,colSpan,"log_display_content","main")' ../ssi/asi_record_display.asp
	
	rsDB.Close
	set rsDB = Nothing
	
	colSpan = 2
%>
</table>
</center></div>

<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>

<form method='post' action='<%=frameName%>.asp?search=yes' id='searchForm' name='searchForm'>
<input type='hidden' name='sortBy' value='<%=sortBy%>'>
<input type='hidden' name='lowHigh' value='<%=lowHigh%>'>

  <tr>
	<td colspan='<%=colSpan%>'>Search:&nbsp;
	     <select class='selectFieldFormat' name='searchField' onChange='document.searchForm.searchText.focus();'>
		  <option value='select'>- Select a field</option>
		  <option value='groupCode' <%=groupCodeSearch%>>Group code</option>
		  <option value='groupName' <%=groupNameSearch%>>Group name</option>
		 <!-- <option value='leaderName' <%=leaderNameSearch%>>Certified Practitioner's name</option>-->
		  <option value='ID' <%=IDSearch%>>Group Leader ID#</option>
		  <option value='activeRecord' <%=activeRecordSearch%>>Active groups</option>
		  <option value='inActiveRecord' <%=inActiveRecordSearch%>>In-Active groups</option>
		  <option value='openGroups' <%=openGroupsSearch%>>Open groups</option>
		  <option value='closedGroups' <%=closedGroupsSearch%>>Closed groups</option>
		  <option value='closedGroupsRecent' <%=closedGroupsRecentSearch%>>Recently closed groups</option>
		  <option value='groupTypeID2' <%=groupTypeID2Search%>>360&deg; feedback groups</option>
		  <option value='adminGroups' <%=adminGroupsSearch%>>Administrative groups</option>
		  <option value='asiAllowed' <%=asiAllowedSearch%>>Groups allowed to use ASI online</option>
		  <option value='oasiAllowed' <%=oasiAllowedSearch%>>Groups allowed to use OASI online</option>
		  <option value='assetAllowed' <%=assetAllowedSearch%>>Groups allowed to use ASSET online</option>
		  <option value='resultsAccess' <%=resultsAccessSearch%>>Groups with results allowed</option>
		  <option value='dateAdded' <%=dateAddedSearch%>>Date the group was added</option>
		  <option value='year' <%=yearSearch%>>Year the group was added</option>
		  <option value='monthYear' <%=monthYearSearch%>>Month/year the group was added</option>
		</select>&nbsp;for:&nbsp;<input class='searchTextFormat' name='searchText' size='12' value='<%=session("searchText")%>'>&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:document.searchForm.submit();' class='linkMed'>Do the search</a></form></td>
	</tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>