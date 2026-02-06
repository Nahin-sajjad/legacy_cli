<%
'	Version 1.1 : 12/20/2006, 12/21/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	
'	Steps to add the keyword tracker component:
'	1) Copy the keywords_blank.mdb database into the _private/ folder and rename keywords.mdb
'	2) Add these lines to the root/ssi/dbconn.asp file:
'		keywordsPath = Server.MapPath("/_private/keywords.mdb")
'		keywordsConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & keywordsPath & ";"
'	3) Copy the keywords.asp, keywords_edit.asp and keywords_update.asp files into the root/kb/ folder
'	4) Add a link to the Targeted Keyword Phrase component on the admin/reports.asp page
'	5) Copy the 5 icon_system_keywords images into the root/images/system/ folder
'	6) Add case "keywords" to the root/ssi/popup_table_info.asp file
'	7) Add .tableFont3 to styles.css with BACKGROUND-COLOR: #dddddd;

'	This page is created as an ASP variable which allows these functions:
'	1)	Page create through the autoCreate server scheduled task:
'		(page data assembled and emailed automatically)
'	2)	Page viewed by administrator:
'		(page data assembled and displayed with search and email options)
'	3)	Page emailed by administrator:
'		(page data assembled, extra text added, emailed and then display page with status message and search and email options)
	
	autoCreate = false 'true ' for testing
	task = Request.QueryString("task")
	if task = "auto" then
		autoCreate = true
		else
			if not session("adminAccess") then Response.Redirect("keywords.asp")
'			if not session("webmasterAccess") then Response.Redirect("keywords.asp")
'			if not session("adminAccess") then Response.Redirect("../admin/login.asp?task=logout")
'			if not session("passAccess") then Response.Redirect("../admin/login.asp?task=logout")
	end if

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	
'	+++++	Define page vars
	frameName = "keywords"
	pageSingle = "keyword phrase"
	pageMultiple = "keyword phrases"
	tableWidth = 600
	colSpan = 2
	
	emailTableWidth = 600
	emailColSpan = 16
		
	pageTitle = "Targeted Keyword Phrases"
	basepageTitle = "<a href='../admin/reports.asp' class='linkHeading'>Reports:</a>&nbsp;"

	set rsDB = Server.CreateObject("ADODB.Recordset")
	
'	+++++	Set up record count text
'	if lcase(session("documentYear")) <> "all" then
	'	yearFilter = " AND (dateAdded >= #1/1/" & session("documentYear") & "# AND dateAdded <= #12/31/" & session("documentYear") & "#)"
'		yearFilter = " AND (dateUpdated >= #1/1/" & session("documentYear") & "# AND dateUpdated <= #12/31/" & session("documentYear") & "#)"
'		yearFilterText = " from the year " & session("documentYear")
'		else
			yearFilterText = " from all years"
'	end if

'	+++++	Determine search state
'			Filter also 5/10/6
	select case Request.QueryString("search")
		case "yes"
			Session("searchField") = Request.Form("searchField") ' look for form field first
			Session("searchText") = Request.Form("searchText") ' look for form field first
			Session("searchFilter") = Request.Form("searchFilter") ' look for form field first ' 5/10/6
			if Request.QueryString("searchField") <> "" then Session("searchField") = Request.QueryString("searchField")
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
	
	session("searchText") = trim(replace(Session("searchText"),chr(34),""))' remove " from SQL statement

	if Session("searchText") <> "" and isNumeric(Session("searchText")) and Session("searchField") <> "year" then Session("searchField") = "keywordID"

'	+++++	Set up search criteria for SQL SELECT statement
	select case Session("searchField")
		case "keywordID"
			if not isNumeric(Session("searchText")) or Session("searchText") = "" then Session("searchText") = 0
		'	SQLsearch = " WHERE keywords.keywordID LIKE ""%" & Session("searchText") & "%"""
			SQLsearch = " WHERE keywords.keywordID=" & Session("searchText")
			rCountText = "<!-!> with '" & Session("searchText") & "' in the keyword ID number on file."
			keywordsIDSearch = " selected"

		case "page"
			SQLsearch = " WHERE (targetPage LIKE ""%" & Session("searchText") & "%"")"
			rCountText = "The website page a keyword phrases ranks on in " & engineName & "<br><!-!> with '" & Session("searchText") & "' in the targeted page name on file."
			docNameSearch = " selected"

		case "dateAdded"
			if isDate(Session("searchText")) then
				SQLsearch = " WHERE dateAdded=#" & Session("searchText") & "#"
				rCountText = "<!-!> added '" & Session("searchText") & "' on file."
				else
					SQLsearch = " WHERE keywords.keywordID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Please enter a proper date in the format month/day/year."
			end if	
			dateAddedSearch = " selected"
			
		case "year"
			if isNumeric(Session("searchText")) then
				startDate = dateSerial(Session("searchText"),1,1)
				endDate = dateSerial(Session("searchText"),12,31)
				SQLsearch = " WHERE ( dateAdded BETWEEN #" & startDate & "# AND #" & endDate & "#)"
				rCountText = "<!-!> added in the year " & Session("searchText") & " on file."
				else
					SQLsearch = " WHERE keywords.keywordID=0"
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
					SQLsearch = " WHERE ( dateAdded BETWEEN #" & startDate & "# AND #" & endDate & "#)"
					rCountText = "<!-!> added in " & monthName(theMonth) & " of " & theYear & " on file."
					else
						badSearch = true
				end if
				else
					badSearch = true
			end if
			if badSearch then
				SQLsearch = " WHERE keywords.keywordID=0"
				rCountText = "Error searching for '" & Session("searchText") & "'.  Enter a proper month/year as: 1/2001"
			end if			
			monthYearSearch = " selected"
			
		case "activeRecord"
			SQLsearch = " WHERE activeRecord=true" & yearFilter
			rCountText = "<!-!> set as active" & yearFilterText & " on file."
			yearFilter = ""
			yearFilterText = " from all years"
			Session("searchText") = " " ' trick system to display results
			activeRecordSearch = " selected"
			
		case "inActiveRecord"
			SQLsearch = " WHERE activeRecord=false" & yearFilter
			rCountText = "<!-!> set as in-active" & yearFilterText & " on file."
			yearFilter = ""
			yearFilterText = " from all years"
			Session("searchText") = " " ' trick system to display results
			inActiveRecordSearch = " selected"
			
		case else
			SQLsearch = " WHERE keywords.keywordID > 0" & yearFilter' show all
			rCountText = "<!-!>" & yearFilterText & " on file."
			allRecords = true
	end select

	if not allRecords and Session("searchText") = "" then SQLsearch = " WHERE keywords.keywordID=0"

'	+++++	Set up filter (engines)
	engineID = 1 ' default google
	engineName = null
	engineSearchUrl = null
'	Response.Write("<br>searchFilter=" & Request.form("searchFilter") )
	if isNumeric(session("searchFilter")) and session("searchFilter") <> "" and session("searchFilter") <> "0" then ' apply the filter
		engineID = session("searchFilter")
		else ' set default - display all
			if isNumeric(Request.QueryString("e")) and Request.QueryString("e") <> "" then engineID = Request.QueryString("e")
	end if
	
	rsDB.Open "SELECT engines.engineName, engines.engineSearchUrl FROM engines WHERE engineID=" & engineID, keywordsConn,0,1
	if not rsDB.BOF and not rsDB.EOF then
		engineName = rsDB("engineName")
		engineSearchUrl = rsDB("engineSearchUrl")
	end if
	rsDB.Close
	
	if isNull(engineName) then engineName = "Google"
	if isNull(engineSearchUrl) then engineSearchUrl = "http://www.google.com/search?q="

'	Create an array of keyword phrases from the keywords db table	
	keywordListCount = 0 ' default
	Set cnDB = Server.CreateObject("ADODB.Connection")
	cnDB.Open keywordsConn
'	Set rstGetRows = cnDB.Execute("SELECT top 20 keywords.keywordID, keywords.keyword, keywords.targetPage FROM keywords" & SQLsearch & " ORDER BY keyword ASC")
	Set rstGetRows = cnDB.Execute("SELECT keywords.keywordID, keywords.keyword, keywords.targetPage FROM keywords" & SQLsearch & " ORDER BY keyword ASC")
	if not rstGetRows.bof and not rstGetRows.eof then
		keywordList = rstGetRows.GetRows() ' make array (1,x) 0=ID, 1=Name
		rstGetRows.Close
		keywordListCount = UBound(keywordList, 2)' + 1 ' add 1 to compensate for starting at 0
		else
			dim keywordList(1,0)
			end if
	Set rstGetRows = Nothing
	cnDB.Close
	Set cnDB = Nothing
		
	theYear = year(date())
	if Request.QueryString("year") <> "" then
		theYear = Request.QueryString("year")
		if theYear = "" or not isNumeric(theYear) then theYear = year(date())
	end if	
		
'	New date and email report form fields
	formSubmitted = checkNull(Request.Form("formSubmitted"),"t/f") ' functions_formatting
	defaultSingleEmailSubject = application("domainName") & " " & pageTitle
	singleEmailSubject = defaultSingleEmailSubject
	
	if formSubmitted then ' get form fields
		singleEmail = checkNull(Request.Form("singleEmail"),50)
		singleEmailSubject = checkNull(Request.Form("singleEmailSubject"),"memo")
		singleEmailBody = checkNull(Request.Form("singleEmailBody"),"memo")
		if isNull(singleEmailSubject) or singleEmailSubject = "" then singleEmailSubject = defaultSingleEmailSubject
		
		emailReport = checkNull(Request.Form("emailReport"),"t/f") ' functions_formatting
	end if ' newDates or emailReport
		
'	+++++	Prepare status message if needed
	select case Request.QueryString("msgCode")
		case "0"			
			msgText = "The ID# for that " & pageSingle & " is OK but the database record could not be found.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "1"
			msgText = "The ID# for that " & pageSingle & " could not be determined.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "2"
			msgText = "The " & pageSingle & " has been updated <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "3"
			msgText = "The new " & pageSingle & " has been added to the database <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "4"
			delText = Request.QueryString("delCount") & " " & pageMultiple & " have"
			if Request.QueryString("delCount") = "1" then delText = "1 " & pageSingle & " has"
			msgText = delText & " been deleted <font color='#009900'>successfully</font>.<br>&nbsp;"
		case else
			msgText = ""
	end select

	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_reports.gif' width='18' height='18' border='0'>"
'	pageInfoHtml = "Targeted Keyword Phrases"

%>
 
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 120px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table border='0' cellpadding='0' cellspacing='0' width='100%'>
  <tr>
	<td colspan='<%=colspan%>'>
<%
'	+++++	Set up html block html
'	Add basePageTitle, pageTitle and pageIconHtml
	reportPageTitle =					"<tr class='heading1'>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td colspan='" & emailColSpan-1 & "' width='" & tableWidth-20 & "'><img src='" & getServerImageUrl() & "images/spacer.gif' width='" & tableWidth-20 & "' height='1'></td>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td width='20'><img src='" & getServerImageUrl() & "images/spacer.gif' width='20' height='1'></td>" & chr(10)
	reportPageTitle = reportPageTitle & "</tr><tr class='heading1'>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td height='24' colspan='" & emailColSpan-1 & "'>" & basePageTitle & pageTitle & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td align='right'>" & pageIconHtml & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "</tr>" & chr(10)
	reportPageTitle = getBlockHtmlOpenTable(emailTableWidth,"tableStyle1a") & reportPageTitle & getBlockHtmlCloseTable()' & "&nbsp;"
		
	autoEmailSubject = "Your " & application("companyInitials") & " " & pageTitle & " report"
	
	completeReportPage = "" ' reset.  Will contain all report data in html form
	block1Data = ""

'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block1Data
	
	keywordRankedCount = 0
	rankNumber1Count = 0
	rankTop5Count = 0
	rankTop10Count = 0
	rankTop40Count = 0	
	rowFormat = "tableFont"
	monthRowFormat = "tableFont"
	format1 = "tableFont"
	format2 = "tableFont2"
	
'	Response.Write("keywordListCount=" & keywordListCount)
'	Response.Flush	
	if keywordListCount > 0 then ' if keywordList(0,0) = "" then
		for kCount = 0 to keywordListCount
			block1Data = block1Data & "<tr class='" & rowFormat & "'>" & chr(10)
			
'			+++++	Add search engine link to html (column 1)
			keywordIconHtml = "<a href=""javascript:openPopupWindow('" & engineSearchUrl & replace(keywordList(1,kCount)," ","+") & "',600,800);""><img src='" & getServerImageUrl() & "images/system/icon_system_" & frameName & "_display.gif' width='18' height='18' border='0'></a>" & chr(10)
			if emailReport then keywordIconHtml = "<a href='" & engineSearchUrl & replace(keywordList(1,kCount)," ","+") & "' target='_blank'><img src='" & getServerImageUrl() & "images/system/icon_system_" & frameName & "_display.gif' width='18' height='18' border='0'></a>" & chr(10)
			block1Data = block1Data & "  <td height='18'>" & keywordIconHtml & "</td>" & chr(10)
	'		block1Data = block1Data & "  <td height='18'><a href='" & engineSearchUrl & replace(keywordList(1,kCount)," ","+") & "' target='_blank' class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_" & frameName & "_display.gif' width='18' height='18' border='0'></a></td>" & chr(10)
	'		block1Data = block1Data & "  <td height='18'><a href=""javascript:openPopupWindow('" & engineSearchUrl & replace(keywordList(1,kCount)," ","+") & "',600,800);"" class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_" & frameName & "_display.gif' width='18' height='18' border='0'></a></td>" & chr(10)

'			+++++	Add keyword name to html (column 2)
			keywordNameHtml = "<a href='" & frameName & "_edit.asp?ID=" & keywordList(0,kCount) & "&e=" & engineID & "' class='tableLink'>" & keywordList(1,kCount) & "</a>"
			if not session("webmasterAccess") then keywordNameHtml = "<a href=""javascript:openPopupWindow('" & engineSearchUrl & replace(keywordList(1,kCount)," ","+") & "',600,800);"" class='tableLink'>" & keywordList(1,kCount) & "</a>"
			if emailReport then keywordNameHtml = "<a href='" & engineSearchUrl & replace(keywordList(1,kCount)," ","+") & "' target='_blank' class='tableLink'>" & keywordList(1,kCount) & "</a>" & chr(10)
			block1Data = block1Data & "  <td>&nbsp;" & keywordNameHtml & "</td>" & chr(10)

'			Find the last recorded results for a keyword
			keywordResults = 0		
			SQL = "SELECT keywordStats.results FROM keywordStats WHERE engineID=" & engineID & " AND keywordID=" & keywordList(0,kCount) & " ORDER BY dateUpdated DESC LIMIT 1"
			rsDB.Open SQL, keywordsConn,0,1
			if not rsDB.bof and not rsDB.eof then keywordResults = rsDB("results")
			rsDB.Close
			
'			+++++	Add results to html (column 3)
			if keywordResults > 1000000 then
				keywordResultsHtml = (formatNumber(round(keywordResults / 1000000,1),1,0,0,-1)) & "M"
				else
					keywordResultsHtml = formatNumber(keywordResults,0,0,0,-1)
			end if
			resultsHtml = "<a href='" & frameName & "_edit.asp?ID=" & keywordList(0,kCount) & "&e=" & engineID & "' class='tableLink'>" & keywordResultsHtml & "</a>"
			if not session("webmasterAccess") then resultsHtml = "<a href=""javascript:openPopupWindow('" & engineSearchUrl & replace(keywordList(1,kCount)," ","+") & "',600,800);"" class='tableLink'>" & keywordResultsHtml & "</a>"
			if emailReport then resultsHtml = "<a href='" & engineSearchUrl & replace(keywordList(1,kCount)," ","+") & "' target='_blank' class='tableLink'>" & keywordResultsHtml & "</a>" & chr(10)
			
			block1Data = block1Data & "  <td align='right'>" & resultsHtml & "&nbsp;</td>" & chr(10)
			
			monthRowFormat = format2
			rankToDisplay = -1
			averageCount = 0
			rankTotal = 0
			lastRank = 0
			
			for c = 1 to 12 ' cycle through months ' (columns 4 to 15)
'			for c = 11 to 12 ' cycle through months
				if dateSerial(theYear,c,1) < date() then
					SQL = "SELECT keywordStats.rank FROM keywordStats"
					SQL = SQL & " WHERE engineID=" & engineID & " AND keywordID=" & keywordList(0,kCount)' & " AND (dateUpdated >= #" & dateSerial(theYear,c,1) & "# AND dateUpdated <= #" & dateSerial(theYear,c+1,0) & "# 
					SQL = SQL & " AND (dateAdded>=#" & dateSerial(theYear,c,1) & "# AND dateAdded<=#" & dateSerial(theYear,c+1,0) & "#)"
'					Response.Write("<br>SQL=" & SQL)
			
					keywordRank = 0 ' default
					rsDB.Open SQL, keywordsConn,1,1
					if not rsDB.BOF and not rsDB.EOF then ' found
						rankToDisplay = rsDB("rank")
						rankToDisplayHtml = rankToDisplay
						if rankToDisplay <= 40 then rankToDisplayHtml = "<font color='#3399cc'><b>" & rankToDisplay & "</b></font>"
						if rankToDisplay <= 10 then rankToDisplayHtml = "<font color='#CC9933'><b>" & rankToDisplay & "</b></font>"
						if rankToDisplay = 1 then rankToDisplayHtml = "<font color='#990000'><b>" & rankToDisplay & "</b></font>"
						if rankToDisplay = 0 then rankToDisplayHtml = "<font color='#000000'>X</font>"
													
						else ' no new record, use last months
							rankToDisplayHtml = "<font color='#999999'>" & rankToDisplay & "</font>"
							if rankToDisplay = 0 then rankToDisplayHtml = "<font color='#999999'>X</font>"
					end if
					rsDB.close
					
					if rankToDisplay = -1 then rankToDisplayHtml = "<font color='#999999'>-</font>"
					
					if rankToDisplay > 0 then
						averageCount = averageCount + 1
						rankTotal = rankTotal + rankToDisplay
						lastRank = rankToDisplay
					end if
					
					else ' past present date
						rankToDisplayHtml = "<font color='#666666'>-</font>"
				end if ' dateSerial(theYear,c,1) < date()
		
'				+++++	Add monthly ranks to html
				block1Data = block1Data & "  <td align='center' class='" & monthRowFormat & "'>" & rankToDisplayHtml & "</td>" & chr(10)
				
				if monthRowFormat = format1 then
					monthRowFormat = format2
					else
						monthRowFormat = format1
				end if
					
			next ' month
			
			if lastRank > 0 then
				keywordRankedCount = keywordRankedCount + 1
				
				if lastRank = 1 then
					rankNumber1Count = rankNumber1Count + 1
					else if lastRank <= 5 then
						rankTop5Count = rankTop5Count + 1
						else if lastRank <= 10 then
							rankTop10Count = rankTop10Count + 1
							else if lastRank <= 40 then
								rankTop40Count = rankTop40Count + 1
							end if
						end if
					end if
				end if
			end if
			
'			+++++	Add average rank to html (column 16)	
			averageRankHtml = "-"
			if averageCount > 0 then
				averageRankHtml = round(rankTotal/averageCount,0) ' 12/6/6
				if rankTotal/averageCount <= 40 then averageRankHtml = "<font color='#3399cc'><b>" & round(rankTotal/averageCount,0) & "</b></font>"
				if rankTotal/averageCount <= 10 then averageRankHtml = "<font color='#CC9933'><b>" & round(rankTotal/averageCount,0) & "</b></font>"
				if rankTotal/averageCount = 1 then averageRankHtml = "<font color='#990000'><b>" & round(rankTotal/averageCount,0) & "</b></font>"
			end if
			block1Data = block1Data & "  <td align='center' class='" & monthRowFormat & "'>" & averageRankHtml & "</td>" & chr(10)
			block1Data = block1Data & "</tr>" & chr(10)
					
			if rowFormat = "tableFont" then
				rowFormat = "tableFont2"
				format1 = "tableFont2"
				format2 = "tableFont3"
				else
					rowFormat = "tableFont"
					format1 = "tableFont"
					format2 = "tableFont2"
			end if
		next ' kCount = 0 to keywordListCount
		
		block1ColumnHeadings =				  "<tr class='tableHeading2'>" & chr(10)
	'	block1ColumnHeadings = block1ColumnHeadings &	  "  <td valign='bottom'>&nbsp;</td>" & chr(10)
		block1ColumnHeadings = block1ColumnHeadings &	  "  <td colspan='2' valign='bottom'>&nbsp;" & formatS(keywordListCount,"Targeted Keyword Phrase","Targeted Keyword Phrases") & "</td>" & chr(10)
		block1ColumnHeadings = block1ColumnHeadings &	  "  <td valign='bottom'>&nbsp;Results</td>" & chr(10)
		for c = 1 to 12
			block1ColumnHeadings = block1ColumnHeadings & "  <td valign='bottom' align='center' width='20'>" & left(monthName(c,1),1) & "</td>" & chr(10)
		next
		block1ColumnHeadings = block1ColumnHeadings &	  "  <td valign='bottom' align='center'>Avg.</td>" & chr(10)
		block1ColumnHeadings = block1ColumnHeadings &	  "</tr>" & chr(10)
		block1Data = block1ColumnHeadings & block1Data
	
		else ' keywordListCount = 0 ' no keywords found
			block1Data =				  "<tr class='fontMed'>" & chr(10)
			block1Data = block1Data &	  "  <td colspan='" & emailColSpan & "' align='center'><b>No Targeted Keyword Phrases are on file</b><br>&nbsp;</td>" & chr(10)
			block1Data = block1Data &	  "</tr>" & chr(10)
	end if
	
'	+++++	Prepare block1 searchFilter (engineID) & page name search
	block1Filter =				  "<form method='post' action='" & frameName & ".asp?search=yes' id='filterForm' name='filterForm'>"
	block1Filter = block1Filter & "<input type='hidden' name='sortBy' value='" & sortBy & "'>"
	block1Filter = block1Filter & "<input type='hidden' name='lowHigh' value='" & lowHigh & "'>"
	block1Filter = block1Filter & "<input type='hidden' name='searchField' value='page'>"
'	block1Filter = block1Filter & "<input type='hidden' name='searchField' value=""" & Session("searchField") & """>"
'	block1Filter = block1Filter & "<input type='hidden' name='searchText' value=""" & Session("searchText") & """>"
	block1Filter = block1Filter & "<tr>"
    block1Filter = block1Filter & "  <td colspan='" & emailColSpan & "'><img src='../images/spacer.gif' width='" & emailTableWidth & "' height='2'></td>"
	block1Filter = block1Filter & "</tr>"
	block1Filter = block1Filter & "<tr>"
	block1Filter = block1Filter & "<td colspan='3' align='left'><img src='../images/system/icon_system_" & frameName & "_display.gif' width='18' height='18' border='0'>&nbsp;"
	block1Filter = block1Filter & "<select class='selectFieldFormat' name='searchFilter' onChange='document.filterForm.submit();'>" & chr(10)
	
	rsDB.Open "SELECT engines.engineID, engines.engineName FROM engines ORDER BY engineName", keywordsConn,0,1
	while not rsDB.eof
		block1Filter = block1Filter & "<option value='" & rsDB("engineID") & "'"
	'	if cStr(Session("searchFilter")) = cStr(rsDB("engineID")) then block1Filter = block1Filter & " selected"
		if cStr(engineID) = cStr(rsDB("engineID")) then block1Filter = block1Filter & " selected"
		block1Filter = block1Filter & ">" & rsDB("engineName") & "</option>" & chr(10)
		rsDB.MoveNext
	wend
	rsDB.close
	
'	block1Filter = block1Filter & "<option value=''>- Show all search engines</option>" & chr(10)
	block1Filter = block1Filter & "  </select>&nbsp;"
	block1Filter = block1Filter & "  </td>" & chr(10)
	block1Filter = block1Filter & "  <td colspan='" & emailColSpan-3 & "' align='right'><a href='javascript:document.filterForm.submit();' class='linkMed'><img src='../images/system/icon_system_search.gif' width='18' height='18' border='0'>&nbsp;"
	block1Filter = block1Filter & "Targeted page filter</a> <input type='text' class='editFormTextFormatShort' size='20' name='searchText' value=""" & Session("searchText") & """>&nbsp;<a href=""javascript:document.filterForm.searchText.value='';document.filterForm.searchField.value='';document.filterForm.submit();"" class='linkMed'><img src='../images/nav_dot.gif' width='10' height='18' border='0'>&nbsp;Show All</a></td>" & chr(10)
	block1Filter = block1Filter & "</tr></form>" & chr(10)
	
'	+++++	Prepare block1 extra items msgText
	block1Extra = ""
	if msgText <> "" then 
		block1Extra = block1Extra & "<tr class='fontMed'>" & chr(10)
		block1Extra = block1Extra & "  <td align='center' colspan='" & emailColSpan & "'>"
		block1Extra = block1Extra & "&nbsp;<br><img src='" & getServerImageUrl() & "images/system/icon_check.gif' width='18' height='18' border='0'>" & msgText
		block1Extra = block1Extra & "  </td>" & chr(10)
		block1Extra = block1Extra & "</tr>" & chr(10)
	end if
	if session("webmasterAccess") then
		block1Extra = block1Extra & "<tr class='fontMed'>" & chr(10)
		block1Extra = block1Extra & "  <td colspan='" & emailColSpan & "'>"
		block1Extra = block1Extra & "<a href=""javascript:openPopupWindow('../admin/popup_table_display.asp?tableName=keywords',500,300);"" class='linkMed'><b><img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18' border='0'>&nbsp;Modify the " & pageSingle & " list</a>" & chr(10)
		block1Extra = block1Extra & "<br><a href='" & frameName & "_edit.asp?ID=0&e=" & engineID & "' class='linkMed'><b><img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18' border='0'>&nbsp;Add a new " & pageSingle & "</a>"
		block1Extra = block1Extra & "  </td>" & chr(10)
		block1Extra = block1Extra & "</tr>" & chr(10)
	end if
	
	block1Extra = block1Extra & block1Search ' add page name search
	
	
	block1Extra = block1Extra & block1Filter ' add filter html
	block1Extra = getBlockHtmlOpenTable(emailTableWidth,"") & block1Extra & getBlockHtmlCloseTable()' & "&nbsp;"
	
'	+++++	Prepare block1 heading
	rankNumber1Average = 0
	if rankNumber1Count > 0 then rankNumber1Average = round((rankNumber1Count/keywordListCount)*100,0)
	rankNumber10Average = 0
	if rankTop10Count > 0 then rankNumber10Average = round(((rankNumber1Count+rankTop5Count+rankTop10Count)/keywordListCount)*100,0)
	rankNumber40Average = 0
	if rankNumber1Count > 0 then rankNumber40Average = round(((rankNumber1Count+rankTop5Count+rankTop10Count+rankTop40Count)/keywordListCount)*100,0)
	
'	block1Heading =					"  <tr class='fontMed'>" & chr(10)
'	block1Heading = block1Heading & "	<td colspan='" & emailColSpan & "'>&nbsp;<b>Targeted Keyword Phrase Statistics with " & engineName & " for " & theYear & "</b></td>"
'	block1Heading = block1Heading & "  </tr>" & chr(10)
'	block1Heading = block1Heading & getBlockCrLfHtml(emailTableWidth)
	block1Heading =					"  <tr class='heading1'>" & chr(10)
	block1Heading = block1Heading & "	<td class='tableStyle2aDiv' colspan='" & emailColSpan & "' align='left'>Search Engine Rankings from " & engineName & " for " & theYear & "</td>"
	block1Heading = block1Heading & "  </tr>" & chr(10)
	
	if not allRecords then ' Add search information	
		block1Heading =	block1Heading & "  <tr>" & chr(10)
		block1Heading = block1Heading & "    <td colspan='" & emailColSpan & "' align='left'><b>" & replace(rCountText,"<!-!>",formatS(keywordListCount,"Targeted Keyword Phrase","Targeted Keyword Phrases")) & "</b><br>&nbsp;</td>" & chr(10)
		block1Heading = block1Heading & "  </td>" & chr(10)	
	end if
	
	block1Heading =	block1Heading & "  <tr>" & chr(10)
	block1Heading = block1Heading & "	<td colspan='" & emailColSpan & "' align='left'>" & formatS(keywordListCount,"Targeted Keyword Phrase","Targeted Keyword Phrases") & " are being tracked and " & formatS(keywordRankedCount,"is ranked","are ranked") & " in the top 60 search results."
	block1Heading = block1Heading & "<br>" & rankNumber1Count & " ranked #1, " & rankTop5Count+rankNumber1Count & " top five rankings, " & rankTop10Count+rankTop5Count+rankNumber1Count & " top ten rankings, " & rankTop40Count+rankTop10Count+rankTop5Count+rankNumber1Count & " top 40"
	block1Heading = block1Heading & "<br>" & rankNumber1Count & " ranked #1, " & rankTop5Count & " ranked #2-5, " & rankTop10Count & " ranked #6-10, " & rankTop40Count & " ranked #11-40"
	block1Heading = block1Heading & "<br>" & rankNumber1Average & "% of the targeted keyword phrases are ranked #1"
	block1Heading = block1Heading & "<br>" & rankNumber10Average & "% of the targeted keyword phrases are ranked in the top 10"
	block1Heading = block1Heading & "<br>" & rankNumber40Average & "% of the targeted keyword phrases are ranked in the top 40"
	block1Heading = block1Heading & "	</td>" & chr(10)
	block1Heading = block1Heading & "  </tr>" & chr(10)
	block1Heading = block1Heading & getBlockCrLfHtml(emailTableWidth)
	
'	++++++	Assemble block1 table
	block1Data = getBlockHtmlOpenTable(emailTableWidth,"") & block1Heading & block1Data & getBlockHtmlCloseTable()

'	+++++++++++++++++++++++++++++++++++++++
'	+++++	Create report options form html for admin page	
	reportFormOpenHtml =					  "<form method='post' action='" & frameName & ".asp' name='reportForm' id='reportForm'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='formSubmitted' value='true'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='ID' value='" & ID & "'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='newDates' value='true'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='emailReport' value='false'>" & chr(10)
	
	reportFormCloseHtml = "</form>" & chr(10)
	
'	+++++	Create new date range form html for admin page
	otherYearsHtml = "<tr><td colspan='" & colSpan & "' align='left' height='22'><img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;Select another year: "
	for c = 2006  to year(date()) ' 2006 = year site started
		otherYearsHtml = otherYearsHtml & "&nbsp;&nbsp;<a href='" & frameName & ".asp?year=" & c & "' class='linkMed'>" & c & "</a>&nbsp;&nbsp;|"
	next
	otherYearsHtml = otherYearsHtml & "</tr>" & chr(10)
	otherYearsHtml = otherYearsHtml & getBlockCrLfHtml(colSpan)
		
'	+++++	Create email report to an address form html for admin page
	emailFormHtml = makeEmailFormHtml(ID,frameName,emailColSpan,singleEmail,singleEmailSubject,singleEmailBody) ' functions_formatting

'	+++++++++++++++++++++++++++++
'	+++++	Create html for all pages
	completeReportPage = block1Data
	
	msgCode = 0
	if emailReport then ' email report to a single email address
		if not isNull(parseEmail(singleEmail)) then	' valid email address ' ssi/functions_formatting		
			if isNull(singleEmailSubject) then singleEmailSubject = defaultSingleEmailSubject

			singleEmailBodyHtml =						"<tr>" & chr(10)
			singleEmailBodyHtml = singleEmailBodyHtml & "  <td colspan='" & emailColSpan & "'>&nbsp;<br>" & parseCR(singleEmailBody) & "<br>&nbsp;</td>" & chr(10)
			singleEmailBodyHtml = singleEmailBodyHtml & "</tr>" & chr(10)
			if isNull(singleEmailBody) then singleEmailBodyHtml = ""

'			+++++	Assemble page to email
			htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & singleEmailBodyHtml & getBlockHtmlCloseTable() & completeReportPage & getBlockHtmlFooter()
'			htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & singleEmailBodyHtml & getBlockHtmlCloseTable() & addFrame( completeReportPage,emailTableWidth,"#eeeeee",true) & getBlockHtmlFooter()
'			Response.Write ( htmlEmailMessage )
			
'			+++++	Email report to single email address
			call sendEmail(singleEmail, Application("mainEmail"),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting
'			+++++	Email copy of report to the site admin
			call sendEmail(application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting

			msgCode = 2 ' report emailed
				
			else
				msgCode = 1 ' not valid email address
		end if
	end if
					
'	+++++	Prepare status messages
	select case msgCode
		case "1"
			msgText = "Please enter a valid email address to send this report to.<br>&nbsp;"
		case "2"
			msgText = "The report has been emailed <font color='#009900'>successfully</font>.<br>&nbsp;"
		case else
			msgText = ""
	end select

	if msgText <> "" then
		Response.Write("</td></tr>")
		call displayMsg(msgText) ' functions_extras
		Response.Write("<tr><td colspan='" & colSpan & "' align='center'>" & chr(10))
	end if
	
	if autoCreate then ' do scheduled task - Auto email report to adminEmail
'		+++++	Assemble page to email
		autoEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & completeReportPage & getBlockHtmlFooter()
'		autoEmailMessage = getBlockHtmlHead() & addFrame(getBlockHtmlOpenTable(emailTableWidth,"") & completeReportPage & getBlockHtmlCloseTable(),emailTableWidth,"#eeeeee",true) & getBlockHtmlFooter()
'		Response.Write ( autoEmailMessage )

'		+++++	Email copy of report to the site owner and admin
		call sendEmail(application("mainEmail"), Application("mainEmail"),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
		call sendEmail(application("adminEmail"), Application("mainEmail"),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
		
		Response.Write("Referrers report created") ' scheduled task run response message
		
		else ' display page in browser
'			+++++	Add extra report options 
			Response.Write(reportPageTitle & block1Extra & completeReportPage & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & otherYearsHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())
'			Response.Write(addFrame( completeReportPage,emailTableWidth,"#eeeeee",false) & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & otherYearsHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())
	end if
	
	set rsDB = Nothing

%>
	</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>