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

<!--#include virtual='/ssi/functions_formatting.asp'-->

	
<%
'	+++++	Define page vars
	pageSingle = "L-BL Inventory"
	pageMultiple = "L-BL Inventories"
	rCountText = "<!-!> on file." '	<!-!> is replaced on display
	frameName = "inventory"
	tableWidth = 600
	colSpan = 8

	pageTitle = "View and Search"
	basePageTitle = "<a href='../kb/menu_inventory.asp' class='linkHeading'>Inventories:</a>&nbsp;"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
'	+++++	Set up record count text
	if lcase(session("instrumentYear")) <> "all" then
		yearFilter = " AND (lblDate >= '" & session("instrumentYear") & "-01-01' AND lblDate <= '" & session("instrumentYear") & "-12-31')"
'		yearFilter = " AND (dateUpdated >= #1/1/" & session("instrumentYear") & "# AND dateUpdated <= #12/31/" & session("instrumentYear") & "#)"
		yearFilterText = " from the year " & session("instrumentYear")
		else
			yearFilterText = " from all years"
	end if

'	+++++	Determine search state
'			Filter also 5/10/6
	select case Request.QueryString("search")
		case "yes"
			Session("searchField") = Request.Form("searchField") ' look for form field first
			Session("searchText") = Request.Form("searchText") ' look for form field first
			Session("searchFilter") = Request.Form("searchFilter") ' look for form field first ' 5/10/6
			if Request.QueryString("searchField") <> "" then Session("searchField") = Request.QueryString("searchField") ' ver 2.0 5/1/2005
			if Request.QueryString("searchText") <> "" then Session("searchText") = Request.QueryString("searchText")
			if Request.QueryString("searchFilter") <> "" then Session("searchFilter") = Request.QueryString("searchFilter") ' 5/10/6
		case "hold"
			Session("searchField") = Session("searchField")
			Session("searchText") = Session("searchText")
			Session("searchFilter") = Session("searchFilter") ' 5/10/6
		case else
			Session("searchField") = ""
			Session("searchText") = ""
			Session("searchFilter") = "" ' 5/10/6
	end select
	
	session("searchText") = trim(replace(Session("searchText"),chr(34),"")) ' remove " from SQL statement
	
	if Session("searchText") <> "" and isNumeric(Session("searchText")) and Session("searchField") <> "year" then
		if Session("searchField") <> "groupCode" then Session("searchField") = "ID"
'		Session("searchField") = "ID"
	end if

'	+++++	Check for db composite or asset ID#'s
	if not isNull(Session("searchText")) and Session("searchText") <> "" and Request.QueryString("msgCode") = "" then
		if Session("searchField") = "compositeID" then
			if lCase(right(Session("searchText"),1)) = "c" then Response.Redirect("composites_db_edit.asp?compositeID=" & Session("searchText"))
		end if
		if Session("searchField") = "assetID" then
			if lCase(right(Session("searchText"),1)) = "a" then Response.Redirect("asset_edit.asp?ID=" & Session("searchText"))
		end if
	end if
	
'	+++++	Set up search criteria for SQL SELECT statement
	if Session("searchField") = "ID" and len(Session("searchText")) > 1 then
		Session("searchText") = uCase(Session("searchText"))
	
	'	if right(Session("searchText"),1) = "A" then Session("searchField") = "assetID"
	'	if right(Session("searchText"),1) = "C" then Session("searchField") = "compositeID"
		
		select case right(Session("searchText"),1)
			case "A"
				Session("searchField") = "assetID"
				
			case "C"
				Session("searchField") = "compositeID"
				
			case "G","M","F"
				Response.redirect("../" & application("graphFolder") & "/graph_setup.asp?ID=" & Session("searchText")) ' create an overlay
				
		end select
				
		if len(Session("searchText")) > 2 then
			select case right(Session("searchText"),2)					
				case "GO","MO","FO"
					Response.redirect("../" & application("graphFolder") & "/graph_setup.asp?ID=" & Session("searchText")) ' create an overlay

			end select
		end if ' > 2
		
	end if ' > 1
			
	select case Session("searchField")
		case "ID"
			if session("searchText") <> "" then
		'		if lcase(right(session("searchText"),1)) = "a" then Response.Redirect("composites_db_edit.asp?compositeID=" & Session("searchText") )
		'		if lcase(right(session("searchText"),1)) = "c" then Response.Redirect("asset_edit.asp?ID=" & Session("searchText") )
				
		'		SQLsearch = " WHERE contact.ID LIKE '%" & Session("searchText") & "%'"
				SQLsearch = " WHERE contact.ID=" & Session("searchText")
				if isNumeric(Session("searchText")) then
					session("menuIdNum") = cDbl(Session("searchText"))
					onLoadMenu = "parent.nav.document.menuIdNum.searchText.value='" & Session("searchText") & "';"
					else
						SQLsearch = " WHERE contact.ID=-1"
				end if
				rCountText = "<!-!> with '" & Session("searchText") & "' in the CLI ID# on file."
				IDSearch = " selected"
			end if
		
		case "compositeID"
			if Request.QueryString("msgCode") = "" then Response.Redirect("composites_db_edit.asp?compositeID=" & Session("searchText") )
			SQLsearch = " WHERE contact.ID < 0 "
		
		case "assetID"
			if Request.QueryString("msgCode") = "" then Response.Redirect("asset_edit.asp?ID=" & Session("searchText") )
			SQLsearch = " WHERE contact.ID < 0 "
		
		case "fullName"
			if inStr(Session("searchText")," ") > 1 then
				firstName = left(Session("searchText"),inStr(Session("searchText")," ")-1)
				lastName = mid(Session("searchText"),inStr(Session("searchText")," ")+1)
				SQLsearch = " WHERE (firstName LIKE '%" & firstName & "%' AND lastName LIKE '%" & lastName & "%')"' AND activeRecord=true"
				else
					SQLsearch = " WHERE (firstName LIKE '%" & Session("searchText") & "%' OR lastName LIKE '%" & Session("searchText") & "%')"' OR ID LIKE ""%" & Session("searchText") & "%"" AND activeRecord=true"
			end if
			rCountText = "<!-!> with '" & Session("searchText") & "' in the name on file."
			fullNameSearch = " selected"
			sortBy = "lastName"
			
		case "firstName"
			SQLsearch = " WHERE firstName LIKE ""%" & Session("searchText") & "%"""
			rCountText = "<!-!> with '" & Session("searchText") & "' in the first name on file."
			firstNameSearch = " selected"
			sortBy = "firstName"
		
		case "lastName"
			SQLsearch = " WHERE lastName LIKE ""%" & Session("searchText") & "%"""
			rCountText = "<!-!> with '" & Session("searchText") & "' in the last name on file."
			lastNameSearch = " selected"
			sortBy = "lastName"
			
		case "email"
			SQLsearch = " WHERE email LIKE ""%" & Session("searchText") & "%"""
			rCountText = "<!-!> with '" & Session("searchText") & "' in the email address on file."
			emailSearch = " selected"
			sortBy = "firstName"
				
		case "groupCode"
			SQLsearch = " WHERE groupCode=" & Session("searchText")
			rCountText = "<!-!> in group '" & Session("searchText") & "' on file."
			groupCodeSearch = " selected"
		'	sortBy = "groupCode"
			if Session("searchText") <> "" and isNumeric(Session("searchText")) then
				groupInfoHtml = "<br><a href='groups_display.asp?groupCode=" & Session("searchText") & "' class='linkMed'><img src='../images/system/icon_system_log.gif' width='18' height='18' border='0'>&nbsp;View Group " & Session("searchText") & " Details</a>"
				editGroupHtml = "&nbsp;&nbsp;&nbsp;&nbsp;<a href='log_edit.asp?gc=" & Session("searchText") & "' class='linkMed'><img src='../images/system/icon_system_log_edit.gif' alt='Edit group log' width='18' height='18' border='0'>&nbsp;Edit the Group " & Session("searchText") & " Log Entry</a>"
				
				session("menuGroupCode") = cDbl(Session("searchText"))
				onLoadMenu = "parent.nav.document.menuGroupCode.searchText.value='" & Session("searchText") & "';"
				else
					SQLsearch = " WHERE contact.ID=-1"
			end if
	
		case "lblVersion"
			SQLsearch = " WHERE lblVersion='" & Session("searchText") & "'"
			rCountText = "<!-!> with '" & Session("searchText") & "' as a LBL Version on file."
			lblVersionSearch = " selected"
			sortBy = "lblDate"
		'	if lcase(session("instrumentYear")) <> "all" and Session("searchText") <> "13A" then
		'		SQLsearch = SQLsearch & " AND (lblDate >= #1/1/" & session("instrumentYear") & "# AND lblDate <= #12/31/" & session("instrumentYear") & "#)"
		'		rCountText = "<!-!> from the year " & session("instrumentYear") & " with '" & Session("searchText") & "' as a LBL Version on file."
		'	end if
			
		case "composites"
			SQLsearch = " WHERE lblVersion='13G' OR lblVersion='13GO' OR lblVersion='13M' OR lblVersion='13MO' OR lblVersion='13F' OR lblVersion='13FO'"
			rCountText = "<!-!> that are composites are on file."
			lblVersionSearch = " selected"
			Session("searchText") = " " ' trick system to display results
			sortBy = "lblDate"
			
	'	case "orgID"
	'		if not isNumeric(dataField) then Response.Redirect("inventory.asp?search=hold&msgCode=0") ' no records found
	'		SQLsearch = " WHERE originalID LIKE '%" & Session("searchText") & "%'"
	'		rCountText = "<!-!> with '" & Session("searchText") & "' as the original ASI ID# on file."
	'		orgIDSearch = " selected"
		
		case "dateAdded"
			if isDate(Session("searchText")) then
				SQLsearch = " WHERE lblDate='" & formatDate(Session("searchText")) & "'"
				rCountText = "<!-!> added '" & Session("searchText") & "' on file."
				else
					SQLsearch = " WHERE contact.ID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Please enter a proper date in the format month/day/year."
			end if	
			dateAddedSearch = " selected"
		
		case "year"
			if isNumeric(Session("searchText")) then
				startDate = dateSerial(Session("searchText"),1,1)
				endDate = dateSerial(Session("searchText"),12,31)
				SQLsearch = " WHERE ( lblDate BETWEEN '" & formatDate(startDate) & "' AND '" & formatDate(endDate) & "')"
				rCountText = "<!-!> added in the year " & Session("searchText") & " on file."
				else
					SQLsearch = " WHERE contact.ID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Enter a numeric year."
			end if	
			yearSearch = " selected"
		
		case "monthYear"
			if instr(Session("searchText"),"/") > 0 then
				theMonth = left(Session("searchText"),inStr(Session("searchText"),"/")-1)
				theYear = mid(Session("searchText"),inStrRev(Session("searchText"),"/")+1)
				if isNumeric(theMonth) and isNumeric(theYear) then
					startDate = dateSerial(theYear,theMonth,1)
					endDate = dateSerial(theYear,theMonth+1,1-1)
					SQLsearch = " WHERE ( lblDate BETWEEN '" & formatDate(startDate) & "' AND '" & formatDate(endDate) & "')"
					rCountText = "<!-!> added in " & monthName(theMonth) & " of " & theYear & " on file."
					else
						badSearch = true
				end if
				else
					badSearch = true
			end if
			if badSearch then
				SQLsearch = " WHERE contact.ID=0"
				rCountText = "Error searching for '" & Session("searchText") & "'.  Enter a proper month/year as: 1/2001"
			end if			
			monthYearSearch = " selected"
			
		case "activeRecord"
	'		yearFilter = ""
	'		yearFilterText = " from all years"
			SQLsearch = " WHERE activeRecord=1" & yearFilter
			rCountText = "<!-!> set as active" & yearFilterText & " on file."
			Session("searchText") = " " ' trick system to display results
			activeRecordSearch = " selected"
		
		case "inActiveRecord" ' from tools.asp also
			yearFilter = ""
			yearFilterText = " from all years"
			SQLsearch = " WHERE activeRecord=false" & yearFilter
			rCountText = "<!-!> marked as in-active" & yearFilterText & " on file."
			Session("searchText") = " " ' trick system to display results
			inActiveRecordSearch = " selected"
			
		case "blank"
		'	SQLsearch = " WHERE contact.ID > 0 AND activeRecord=true" & yearFilter ' show all
			SQLsearch = " WHERE contact.ID = -1 AND activeRecord=1" & yearFilter ' show none
		'	rCountText = "<!-!>" & yearFilterText & " currently displaying."
		'	allRecords = true
			Session("searchField") = ""
		
		case "recentActivity" ' 1/14/7 from recent.asp
			yearFilter = ""
			yearFilterText = ""' from all years"
			sortBy = "lblDate"
			SQLsearch = " WHERE dateAdded >= '" & formatDate(date()-14) & "' OR (dateUpdated >= '" & formatDate(date()-14) & "' AND dateAdded <> dateUpdated)" '  AND groupCode < 9000
			rCountText = "<!-!> added or updated in the past 14 days on file. (" & date()-14 & " to " & date() & ")"
			Session("searchText") = " " ' trick system to display results
			recentActivitySearch = " selected"
		
		case "newRecordsAdded" ' 1/14/7 from recent.asp
			yearFilter = ""
			yearFilterText = ""' from all years"
			sortBy = "lblDate"
			SQLsearch = " WHERE dateAdded >= '" & formatDate(date()-14) & "'" '  AND groupCode < 9000
			rCountText = "<!-!> added in the past 14 days on file. (" & date()-14 & " to " & date() & ")"
			Session("searchText") = " " ' trick system to display results
			newRecordsAddedSearch = " selected"
		
		case "updatedRecords" ' 1/14/7 from recent.asp
			yearFilter = ""
			yearFilterText = ""' from all years"
			sortBy = "lblDate"
			SQLsearch = " WHERE dateUpdated >= '" & formatDate(date()-14) & "' AND dateAdded <> dateUpdated" '  AND groupCode < 9000
			rCountText = "<!-!> updated in the past 14 days on file. (" & date()-14 & " to " & date() & ")"
			Session("searchText") = " " ' trick system to display results
			updatedRecordsSearch = " selected"
		
		case "deletedRecords" ' 1/14/7 from recent.asp
			yearFilter = ""
			yearFilterText = ""' from all years"
			sortBy = "lblDate"
			SQLsearch = " WHERE dateAdded >= '" & formatDate(date()-14) & "' AND activeRecord=false" '  AND groupCode < 9000
			rCountText = "<!-!> deleted in the past 14 days on file. (" & date()-14 & " to " & date() & ")"
			Session("searchText") = " " ' trick system to display results
			deletedRecordsSearch = " selected"
			
		case else
			SQLsearch = " WHERE contact.ID > 0 AND activeRecord=1" & yearFilter ' show all
		'	SQLsearch = " WHERE contact.ID = -1 AND activeRecord=true" & yearFilter ' show none
			rCountText = "<!-!>" & yearFilterText & " on file."
			allRecords = true
	end select
	
	if not allRecords and Session("searchText") = "" then SQLsearch = " WHERE contact.ID=0"
	
'	Extra Nav Menu search variable set
	if Session("searchField") = "fullName" or Session("searchField") = "firstName" or Session("searchField") = "lastName" then
		if Session("searchText") <> "" and not isNull(Session("searchText")) then
			session("menuFullName") = Session("searchText")
			onLoadMenu = "parent.nav.document.menuFullName.searchText.value='" & Session("searchText") & "';"
		end if
	end if
	
'	+++++	Set up filter 5/10/6
'	Response.Write("<br>searchFilter=" & Request.form("searchFilter") )
	if not isNull(session("searchFilter")) and inStr(session("searchFilter"),"13") > 0 then ' apply the filter
		SQLfilter = " AND lblVersion='" & session("searchFilter") & "'"
		filterText = "<br>Only <b>'" & session("searchFilter") & "'</b> Inventories are being displayed."
		searchFilterText = "&nbsp;&nbsp;<b>" & session("searchFilter") & "</b>"
		
		allRecords = false
		else ' set default - display all
			SQLfilter = ""
	end if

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
	
	if recentActivitySearch = " selected" or newRecordsAddedSearch = " selected" then
		sortBy = "dateAdded"
		sortOrder = "DESC"
	end if
	
	select case sortBy
		case "contact.ID"
			orderBy = " ORDER BY contact.ID " & sortOrder & ", lblDate DESC"
		case "dateAdded"
			orderBy = " ORDER BY dateAdded " & sortOrder
		case "lblVersion"
			orderBy = " ORDER BY lblVersion " & sortOrder
		case "groupCode"
			orderBy = " ORDER BY groupCode " & sortOrder & ", lblDate DESC"
		case "lblDate"
			orderBy = " ORDER BY lblDate " & sortOrder
		case "lastName"
			orderBy = " ORDER BY lastName " & sortOrder
		'	sortBy = "lastName"
		case else
			orderBy = " ORDER BY contact.ID DESC"
	end select

'	+++++	Prepare status message if needed
	select case Request.QueryString("msgCode")
		case "0"			
			msgText = "The ID# for that " & pageSingle & " is OK but the database record could not be found.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "1"
			msgText = "The ID# for that " & pageSingle & " could not be determined.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "2" ' inventory_edit.asp page displays in place of this page
			msgText = "The " & pageSingle & " has been updated <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "3" ' inventory_edit.asp page displays in place of this page
			msgText = "The new " & pageSingle & " has been added to the database <font color='#009900'>successfully</font>.<br>&nbsp;"
'		case "4" ' inventory_remove.asp page displays in place of this page
'			delText = Request.QueryString("delCount") & " " & pageMultiple & " have"
'			if Request.QueryString("delCount") = "1" then delText = "1 " & pageSingle & " has"
'			msgText = delText & " been deleted <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "5"' comes from inventory_edit, inventory_remove.asp
			msgText = "A contact record with CLI ID# " & ID & " exists<br>but that ID does not exist in the demog or userInfo tables in the database.<br>Please contact the webmaster and report the problem or delete the record.<br>&nbsp;</font>"
		case "6"
			rCountText = "<!-!> with '" & Session("searchText") & "' in the database composite ID# on file."
			compositeIDSearch = " selected"
		case "8" ' graph_setup_overlay
			msgText = "One or both of the record ID#'s (" & Request.QueryString("searchText") & ") are not valid.<br>Please search for and enter the correct ID#'s to create the overlay graph."
		case "9" ' groups_display.asp / reports_group_summary
			msgText = "A valid Group Code could not be determined.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "10"
			msgText = "The CLI ID# and login instructions have been emailed <font color='#009900'>successfully</font>."
			msgText = msgText & "<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='groups_display.asp?groupCode=" & Request.QueryString("groupCode") & "' class='linkMed'>View Group " & Request.QueryString("groupCode") & " Details</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"
		case "11"
			msgText = "The CLI ID# and login instructions <font color='#990000'>could not be emailed</font>."
			msgText = msgText & "<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='groups_display.asp?groupCode=" & Request.QueryString("groupCode") & "' class='linkMed'>View Group " & Request.QueryString("groupCode") & " Details</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"
		case "12" ' groups_display.asp
			msgText = "The Group Code attempting to search for is not valid.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "13"
			msgText = "The compositeID# for that Composite Inventory could not be determined.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "14"			
			msgText = "The compositeID# for that Composite Inventory is OK but<br>the database record could not be found.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "15"
			msgText = "The CLI ID# and login instructions <font color='#990000'>could not be emailed</font>."
			msgText = msgText & "<br>There is no valid email address on file for this subject.<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='groups_display.asp?groupCode=" & Request.QueryString("groupCode") & "' class='linkMed'>View Group " & Request.QueryString("groupCode") & " Details</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"
		
		case "20" ' asset_edit.asp or _update - 9/29/6
			msgText = "The ID# for that ASSET is OK but the database record could not be found.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "21" ' asset_edit.asp or _update - 9/29/6
			msgText = "The ID# for that ASSET could not be determined.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "22" ' asset_update - 9/29/6
			msgText = "The ASSET has been updated <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "23" ' asset_update - 9/29/6
			msgText = "The new ASSET has been added to the database <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "24" ' asset_update - 9/29/6
			delText = Request.QueryString("delCount") & " ASSETS have"
			if Request.QueryString("delCount") = "1" then delText = "1 ASSET has"
			msgText = delText & " been de-activated <font color='#009900'>successfully</font>.<br>&nbsp;"
		
	end select
	if msgText <> "" then msgText = msgText & "<br>&nbsp;"
	
'	++++++	Items per page system
	if isNumeric(Request.QueryString("pageNum")) and Request.QueryString("pageNum") <> "" then
		pageNum = cInt(Request.QueryString("pageNum"))
		else
			pageNum = 1
	end if

	pageIconHtml = "<img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'>"
	pageIconHtml = pageIconHtml & "<img src='../images/system/icon_system_oasi.gif' width='18' height='18' border='0'>"
	pageIconHtml = pageIconHtml & "<img src='../images/system/icon_system_asset.gif' width='18' height='18' border='0'>"
	pageIconHtml = pageIconHtml & "<img src='../images/system/icon_system_composites_group.gif' width='18' height='18' border='0'>"
	
	pageInfoNewHtml = "<a href='" & frameName & "_edit.asp?ID=0&lblVersion=13R' class='linkMed'><img src='../images/system/icon_system_asi_new.gif' width='18' height='18' border='0'>&nbsp;New ASI"' " & pageSingle & "</a>"
	pageInfoNewHtml = pageInfoNewHtml & "<a href='" & frameName & "_edit.asp?ID=0&lblVersion=13AR' class='linkMed'><img src='../images/system/icon_system_a-asi_new.gif' width='18' height='18' border='0'>&nbsp;New A-ASI"' " & pageSingle & "</a>"
	pageInfoNewHtml = pageInfoNewHtml & "<br /><a href='" & frameName & "_edit.asp?ID=0&lblVersion=13O' class='linkMed'><img src='../images/system/icon_system_oasi_new.gif' width='18' height='18' border='0'>&nbsp;New OASI"' " & pageSingle & "</a>"
	pageInfoNewHtml = pageInfoNewHtml & "&nbsp;&nbsp;<a href='" & frameName & "_edit.asp?ID=0&lblVersion=13AO' class='linkMed'><img src='../images/system/icon_system_a-oasi_new.gif' width='18' height='18' border='0'>&nbsp;New A-OASI"' " & pageSingle & "</a>"
	pageInfoNewHtml = pageInfoNewHtml & "<br /><a href='asset_edit.asp?ID=0&lblversion=13A' class='linkMed'><img src='../images/system/icon_system_asset_new.gif' width='18' height='18' border='0'>&nbsp;New ASSET</a>"
	pageInfoNewHtml = pageInfoNewHtml & "<br /><a href='asset_edit.asp?ID=0&lblversion=13TA' class='linkMed'><img src='../images/system/icon_system_asset_new.gif' width='18' height='18' border='0'>&nbsp;New ASSET-T</a>"
	pageInfoNewHtml = pageInfoNewHtml & "&nbsp;&nbsp;<a href='asset_edit.asp?ID=0&lblversion=13PA' class='linkMed'><img src='../images/system/icon_system_asset_new.gif' width='18' height='18' border='0'>&nbsp;New ASSET-P</a>"
	pageInfoNewHtml = pageInfoNewHtml & "<br /><a href='" & frameName & "_edit.asp?ID=0&lblVersion=13EM' class='linkMed'><img src='../images/system/icon_system_evaluator_new.gif' width='18' height='18' border='0'>&nbsp;New Male 360°"' " & pageSingle & "</a>"
	pageInfoNewHtml = pageInfoNewHtml & "<a href='" & frameName & "_edit.asp?ID=0&lblVersion=13AEM' class='linkMed'><img src='../images/system/icon_system_evaluator_new.gif' width='18' height='18' border='0'>&nbsp;New Male A-360°"' " & pageSingle & "</a>"
	pageInfoNewHtml = pageInfoNewHtml & "<br /><a href='" & frameName & "_edit.asp?ID=0&lblVersion=13EF' class='linkMed'><img src='../images/system/icon_system_evaluator_new.gif' width='18' height='18' border='0'>&nbsp;New Female 360°"' " & pageSingle & "</a>"
	pageInfoNewHtml = pageInfoNewHtml & "<a href='" & frameName & "_edit.asp?ID=0&lblVersion=13AEF' class='linkMed'><img src='../images/system/icon_system_evaluator_new.gif' width='18' height='18' border='0'>&nbsp;New Female A-360°"' " & pageSingle & "</a>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<script language="javascript">
<!--
	function deleteBadRecord() {
		if (confirm("This will remove this record from the database and this action is permanent. Do you want to proceed?")) {
			document.deleteRecord.submit();
			}
		}// deleteBadRecord()
// -->
</script>

</head>

<body onLoad="<%=onLoadMenu%>" background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle1a' width='<%=tableWidth%>' cellpadding='0' cellspacing='0'>
  <tr class='heading1'>
	<td width='<%=tableWidth-190%>' colspan='<%=colSpan-1%>'><img src='../images/spacer.gif' width='<%=tableWidth-190%>' height='1'></td>
	<td width='190'><img src='../images/spacer.gif' width='190' height='1'></td>
  </tr>  
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle & searchFilterText%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageIconHtml%></td>
  </tr>
  
<form method='post' action='<%=frameName%>.asp?search=yes' id='filterForm' name='filterForm'>
<input type='hidden' name='sortBy' value='<%=sortBy%>'>
<input type='hidden' name='lowHigh' value='<%=lowHigh%>'>
<input type='hidden' name='searchField' value="<%=Session("searchField")%>">
<input type='hidden' name='searchText' value="<%=Session("searchText")%>">
	  
  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='2'></td>
  </tr>
  <tr>
	<td colspan='2'><%=pageInfoNewHtml%><%=groupInfoHtml%><%=editGroupHtml%></td>
	<td colspan='<%=colSpan-2%>' align='right' width='280'>
	<select class='selectFieldFormat' name='searchFilter' onChange='document.filterForm.submit();'>
		<option value=''>- Select an Inventory type</option>
		<option value='13R'<%if cStr(Session("searchFilter")) = "13R" then Response.Write(" selected")%>>ASI's (13R)</option>
		<option value='13O'<%if cStr(Session("searchFilter")) = "13O" then Response.Write(" selected")%>>OASI's (13O)</option>
		<option value='13AR'<%if cStr(Session("searchFilter")) = "13AR" then Response.Write(" selected")%>>A-ASI's (13AR)</option>
		<option value='13AO'<%if cStr(Session("searchFilter")) = "13AO" then Response.Write(" selected")%>>A-OASI's (13AO)</option>
		<option value='13A'<%if cStr(Session("searchFilter")) = "13A" then Response.Write(" selected")%>>ASSET's (13A)</option>
		<option value='13TA'<%if cStr(Session("searchFilter")) = "13TA" then Response.Write(" selected")%>>ASSET-T's (13TA)</option>
		<option value='13PA'<%if cStr(Session("searchFilter")) = "13PA" then Response.Write(" selected")%>>ASSET-P's (13PA)</option>
		<!--
		<option value='13G'<%if cStr(Session("searchFilter")) = "13G" then Response.Write(" selected")%>>Group Composites (13G)</option>
		<option value='13GO'<%if cStr(Session("searchFilter")) = "13GO" then Response.Write(" selected")%>>Group OASI Comp. (13GO)</option>
		<option value='13F'<%if cStr(Session("searchFilter")) = "13F" then Response.Write(" selected")%>>Female Composites (13F)</option>
		<option value='13FO'<%if cStr(Session("searchFilter")) = "13FO" then Response.Write(" selected")%>>Female OASI Comp. (13FO)</option>
		<option value='13M'<%if cStr(Session("searchFilter")) = "13M" then Response.Write(" selected")%>>Male Composites (13M)</option>
		<option value='13MO'<%if cStr(Session("searchFilter")) = "13MO" then Response.Write(" selected")%>>Male OAIS Comp. (13MO)</option>-->
		<option value=''>- Show all Inventory types</option>
	</select>&nbsp;</td>
  </tr>
</form>

</table>
</center></div>

<div align='center'><center>
<table class='fontMed' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>

<form method='post' action='<%=frameName%>_remove.asp?task=remove' id='deleteForm' name='deleteForm'>

<%
  	call displayMsg(msgText) ' ../ssi/functions_record_display
  
	call setUpRecordsSpacers(tableWidth,colSpan) '../ssi/asi_record_display.asp
  
	if msgCode = "5" then ' contact.id exists but missing in other db table: display delete record button
		Response.Write("<form method='post' name='deleteRecord' action='inventory_remove.asp?msgCode=3'>")
		Response.Write("<tr><td colspan='" & colSpan & "' align='center'>")
		Response.Write("<input type='button' name='deleteIt' value='Delete record #" & ID & "' onClick='deleteBadRecord();'>" & chr(10))
		Response.Write("<input type='hidden' name='ID' value='" & ID & "'>" & chr(10))
		Response.Write("<input type='hidden' name='groupCode' value='Not given'>" & chr(10))
		Response.Write("<input type='hidden' name='msgCode' value='3'>" & chr(10))
		Response.Write("</form>")
		Response.Write("<br>&nbsp;</td></tr>" & chr(10))
	end if

'	SQL = "SELECT contact.* FROM contact"
	SQL = "SELECT contact.*, demog.sex FROM instruments.contact INNER JOIN instruments.demog ON contact.ID=demog.ID"
	if not session("adminAccess") then SQLsearch = SQLsearch & " AND groupCode = " & session("groupCode") ' limited access
	SQL = SQL & SQLsearch & SQLfilter & orderBy
'	Response.Write("<br>SQL=" & SQL )
	rCount = 0
	rsDB.CursorLocation = 3	
	if (Session("searchField") = "lblVersion" and Session("searchText") = "13A") _
	or (Session("searchField") = "lblVersion" and Session("searchText") = "13TA") _
	or (Session("searchField") = "lblVersion" and Session("searchText") = "13PA") _
	or Session("searchFilter") = "13A" _
	or Session("searchFilter") = "13TA" _
	or Session("searchFilter") = "13PA" then
		SQL = "SELECT contact.* FROM asset.contact"
		if not session("adminAccess") then SQLsearch = SQLsearch & " AND groupCode = " & session("groupCode") ' limited access
		SQL = SQL & SQLsearch & SQLfilter & orderBy
		rsDB.Open SQL, assetConn, 1,1 ' use asset.mdb
	else
		rsDB.Open SQL, instConn, 1,1 ' use instruments.mdb
	end if
	
	if not rsDB.BOF AND not rsDB.EOF then ' record(s) found
		if not session("webmasterAccess") then rsDB.filter = "groupCode > 0"' group 0 are old deleted records - only display to a webmaster
		
		rCount = rsDB.recordcount
'		++++++	Items per page display
		if rCount > session("recordsPerPage") then rsDB.Move(((pageNum-1) * session("recordsPerPage")))' position cursor
%>
		<tr class='tableHeading2'>
		  <td align='center' valign='bottom'><a href="javascript:sortColumn('ID')" class='tableHeadingLink'>ID<br>Number</a></td>
		  <td align='center' valign='bottom'><a href="javascript:sortColumn('lblDate')" class='tableHeadingLink'>LBL<br>Date</a></td>
		  <td align='center' valign='bottom'><a href="javascript:sortColumn('lblVersion')" class='tableHeadingLink'>LBL<br>Version</a></td>
		  <td align='center' valign='bottom'><a href="javascript:sortColumn('groupCode')" class='tableHeadingLink'>Group<br>Code</a></td>
		  <td align='left' valign='bottom'><a href="javascript:sortColumn('lastName')" class='tableHeadingLink'>Users Name</a></td>
		  <td align='center' valign='bottom'>&nbsp;</td>
		  <td align='center' valign='bottom'>&nbsp;</td>
		  <td align='center' valign='bottom'>&nbsp;</td>
		</tr>
<%	
		call hr() ' ssi/functions_record_display.asp
		
		rowFormat = "tableFont"
			
		call displaySearchData(tableWidth,colSpan,0) ' ssi/asi_record_display.asp
		
		call hr() ' ssi/functions_record_display.asp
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
	
'	if msgText = "" then call showRecordCount(rCount,pageSingle,pageMultiple,rCountText & filterText,allRecords,frameName)' ../ssi/functions_record_display  6/11/2002
	if Request.QueryString("searchField") <> "blank" then
		call showRecordCount(rCount,pageSingle,pageMultiple,rCountText & filterText,allRecords,frameName)' ../ssi/functions_record_display  6/11/2002
	end if
	
'	++++++	Items per page display
	if rCount > session("recordsPerPage") then
		call showPages(rCount,session("recordsPerPage"),pageNum,frameName) ' ../ssi/functions_record_display
	end if

	if rCount = 1 and Session("searchField") = "ID" then Response.redirect(frameName & "_display.asp?ID=" & Session("searchText"))
	
'	++++++	delete selected icon
%>
	  <tr>
		<td align='right'>&nbsp;<%if session("deleteActive") then Response.Write("<a href='javascript:deleteSelected();' onMouseOver='sendHov();' onMouseOut='sendOut();'><img src='../images/spacer.gif' name='delSelected' width='100' height='22' border='0'></a>")%>
		</td>
	  </tr>
		
  </form>
  
<script language='javaScript'>
<!--
	function searchMenuCheck() {
		var theForm = document.searchForm;
	//	alert(theForm.searchField.options[theForm.searchField.selectedIndex].value);
	//	alert(theForm.searchField.selectedIndex);
	//	alert(theForm.searchField.length);
		
		if (theForm.searchField.selectedIndex+1 == theForm.searchField.length ) { // last entry in drop down 'clear'
			theForm.searchText.value = '';
			theForm.submit();
			} else {
				theForm.searchText.focus();
				}

		} // searchMenuCheck
		
-->
</script>

  <tr>
	<td height='22'>
	  <form method='post' action='<%=frameName%>.asp?search=yes' id='searchForm' name='searchForm'>
	  <input type='hidden' name='sortBy' value='<%=sortBy%>'>
	  <input type='hidden' name='lowHigh' value='<%=lowHigh%>'>Search:&nbsp;
	    <select class='selectFieldFormat' name='searchField' onChange='searchMenuCheck();'>
		  <option value='select'>- Select a field</option>
		  <option value="ID" <%=IDSearch%>>ASI or OASI ID#</option>
		  <option value="groupCode" <%=groupCodeSearch%>>Group code</option>
		  <option value="lblVersion" <%=lblVersionSearch%>>L-BL Version</option>
		  <option value="assetID" <%=assetIDSearch%>>ASSET ID#</option>
		  <option value="compositeID" <%=compositeIDSearch%>>Composite ID#</option>
		  <option value="firstName" <%=firstNameSearch%>>First name</option>
		  <option value="lastName" <%=lastNameSearch%>>Last name</option>
		  <option value="fullName" <%=fullNameSearch%>>Full name</option>
		  <option value='email' <%=emailSearch%>>Email address</option>
		  <option value='inActiveRecord' <%=inActiveRecordSearch%>>In-Active Inventories</option>
		  <option value='activeRecord' <%=activeRecordSearch%>>Active Inventories</option>
		  <!--<option value="orgID" <%=orgIDSearch%>>Original ASI ID#</option>-->
		  <option value='recentActivity' <%=recentActivitySearch%>>Recent 14 Day Activity</option>
		  <option value='newRecordsAdded' <%=newRecordsAddedSearch%>>Recently Added Records</option>
		  <option value='updatedRecords' <%=updatedRecordsSearch%>>Recently Updated Records</option>
		  <option value='deletedRecords' <%=deletedRecordsSearch%>>Recently Deleted Records</option>
		  <option value="dateAdded" <%=dateAddedSearch%>>Date record added</option>
		  <option value="year" <%=yearSearch%>>Year record added</option>
		  <option value="monthYear" <%=monthYearSearch%>>Month/year record added</option>
		  <option value='select'>- Reset search fields</option>
		</select>&nbsp;for:&nbsp;<input class='searchTextFormat' name='searchText' size='12' value='<%=session("searchText")%>'>&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:document.searchForm.submit();' class='linkMed'>Do the search</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">Filter By:&nbsp;<select class='selectFieldFormat' name='searchFilter' onChange='document.searchForm.submit();'>
		<option value=''>- Select an Inventory type</option>
		<option value='13R'<%if cStr(Session("searchFilter")) = "13R" then Response.Write(" selected")%>>ASI's (13R)</option>
		<option value='13O'<%if cStr(Session("searchFilter")) = "13O" then Response.Write(" selected")%>>OASI's (13O)</option>
		<option value='13AR'<%if cStr(Session("searchFilter")) = "13AR" then Response.Write(" selected")%>>A-ASI's (13AR)</option>
		<option value='13AO'<%if cStr(Session("searchFilter")) = "13AO" then Response.Write(" selected")%>>A-OASI's (13AO)</option>
		<option value='13A'<%if cStr(Session("searchFilter")) = "13A" then Response.Write(" selected")%>>ASSET's (13A)</option>
		<option value='13TA'<%if cStr(Session("searchFilter")) = "13TA" then Response.Write(" selected")%>>ASSET-T's (13TA)</option>
		<option value='13PA'<%if cStr(Session("searchFilter")) = "13PA" then Response.Write(" selected")%>>ASSET-P's (13PA)</option>
		<!--
		<option value='13G'<%if cStr(Session("searchFilter")) = "13G" then Response.Write(" selected")%>>Group Composites (13G)</option>
		<option value='13GO'<%if cStr(Session("searchFilter")) = "13GO" then Response.Write(" selected")%>>Group OASI Comp. (13GO)</option>
		<option value='13F'<%if cStr(Session("searchFilter")) = "13F" then Response.Write(" selected")%>>Female Composites (13F)</option>
		<option value='13FO'<%if cStr(Session("searchFilter")) = "13FO" then Response.Write(" selected")%>>Female OASI Comp. (13FO)</option>
		<option value='13M'<%if cStr(Session("searchFilter")) = "13M" then Response.Write(" selected")%>>Male Composites (13M)</option>
		<option value='13MO'<%if cStr(Session("searchFilter")) = "13MO" then Response.Write(" selected")%>>Male OAIS Comp. (13MO)</option>-->
		<option value=''>- Show all Inventory types</option>
	</select></td>
  </tr>
  </form>
<%
'	Personal contact information remains private from their group leader
	Response.Write("<tr><td colspan='" & colSpan & "'>&nbsp;<br><font class='fontSmall'>* Names for ASI and OASI records that <font color='" & personalPrivacyColor & "'>display in this color</font> have requested<br>&nbsp;&nbsp;that their personal contact information remain private from their group leader.</font></td></tr>" & chr(10))
%>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>