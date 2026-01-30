<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com
'	Component ver 1.1 H1 5/4/2006

	Response.Buffer = true

'	This page is created as an ASP variable which allows these functions:
'	1)	Page create through the autoCreate server scheduled task:
'		(page data assembled and emailed automatically)
'	2)	Page viewed by administrator:
'		(page data assembled and displayed with search and email options)
'	3)	Page emailed by administrator:
'		(page data assembled, extra text added, emailed and then display page with status message and search and email options)

'	Set this page as a scheduled task to run sunday mornings at 1:00 am

	autoCreate = false ' use true for testing
	task = Request.QueryString("task")
	if task = "auto" then
		autoCreate = true
		else
			if not session("passAccess") then Response.Redirect("login.asp?task=logout")
	end if

'	function in this page:
'	addNote()
'	addComma()
'	showCheck()
'	getMonths()

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->
	
<%
'	+++++	Define page vars
	frameName = "reports_db_activity"
	tableWidth = 600
	colSpan = 3
	
	emailTableWidth = 600
	emailColSpan = 7

	pageTitle = "Database Activity"
	basePageTitle = "<a href='reports.asp' class='linkHeading'>Reports:</a>&nbsp;"

	serverLogFileName = server.MapPath("/results/dblog/instruments.txt")

'	+++++	Set default date range variables
'	Find current week (Sunday - Saturday) as default
	startDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+1)
	endDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+7)

	if Request.QueryString("week") = "last" then
		startDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+1-7) ' (Sunday - Saturday) as default
		endDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+7-7)
		pageTitle = "Database Activity in the last week"
	end if	
	
	if Request.QueryString("month") <> "" then
		theMonth = Request.QueryString("month")
		if theMonth = "last" then
			startDate = dateSerial(year(date()),month(date())-1,1)
			endDate = dateSerial(year(date()),month(date()),0)
			else
				if not isNumeric(theMonth) or theMonth = "" then theMonth = month(date())
		
				startDate = dateSerial(year(date()),theMonth,1)
				endDate = dateSerial(year(date()),theMonth+1,0)
				if Request.QueryString("year") = "last" then
					startDate = dateSerial(year(date())-1,theMonth,1)
					endDate = dateSerial(year(date())-1,theMonth+1,0)
				end if
		end if
'		pageTitle = "All types of leads submitted"
	end if

'	Set up date variables
	startYear = year(startDate)
	startMonth = month(startDate)
	startDay = day(startDate)
	
	endYear = year(endDate)
	endMonth = month(endDate)
	endDay = day(endDate)
	
'	New date and email report form fields
	formSubmitted = checkNull(Request.Form("formSubmitted"),"t/f") ' functions_formatting
	newDates = checkNull(Request.Form("newDates"),"t/f") ' functions_formatting
	defaultSingleEmailSubject = "Your ASI database activity summary"' & application("domainName")
	singleEmailSubject = defaultSingleEmailSubject
	
	if formSubmitted then ' get form fields
		startMonth = checkNull(Request.Form("startMonth"),"int")
		if isNull(startMonth) or startMonth = "" then startMonth = 1 ' default - january
		if startMonth < 1 or startMonth > 12 then startMonth = 1 ' default - january
		startDay = checkNull(Request.Form("startDay"),"int")
		if isNull(startDay) or startDay = "" then startDay = 1
		startYear = checkNull(Request.Form("startYear"),"int")
		if isNull(startYear) or startYear = "" or startYear > 2100 then startYear = year(date())
		
		endMonth = checkNull(Request.Form("endMonth"),"int")
		if isNull(endMonth or endMonth = "") then endMonth = 12
		endDay = checkNull(Request.Form("endDay"),"int")
		if isNull(endDay) or endDay = "" then endDay = 30
		endYear = checkNull(Request.Form("endYear"),"int")
		if isNull(endYear) or endYear = "" or endYear > 2100 then endYear = year(date())
		
		singleEmail = checkNull(Request.Form("singleEmail"),50)
		singleEmailSubject = checkNull(Request.Form("singleEmailSubject"),"memo")
		singleEmailBody = checkNull(Request.Form("singleEmailBody"),"memo")
		if isNull(singleEmailSubject) or singleEmailSubject = "" then singleEmailSubject = defaultSingleEmailSubject
		
		emailReport = checkNull(Request.Form("emailReport"),"t/f") ' functions_formatting

'		pageTitle = "All types of leads submitted"
'		+++++	Re-configure date range
		startDate = dateSerial(startYear,startMonth,startDay)
		endDate = dateSerial(endYear,endMonth,endDay)
'		Response.Write("<br>startYear=" & startYear & " : startMonth=" & startMonth & " : monthsToUse=" & monthsToUse)
		Response.Write("<br>startDate=" & startDate & " : endDate=" & endDate )

	end if ' newDates or emailReport

	set rsDB = Server.CreateObject("ADODB.Recordset")

'	+++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	Date range used
'	Group 1 to 9999 inventories
	rsDB.Open "SELECT COUNT(ID) AS rangeAsi FROM contact WHERE (lblVersion='13R') AND groupCode > 0 AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", instConn,1,1
	rangeAsi = rsDB("rangeAsi")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeOasi FROM contact WHERE (lblVersion='13O') AND groupCode > 0 AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", instConn,1,1
	rangeOasi = rsDB("rangeOasi")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeAsset FROM contact WHERE groupCode > 0 AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", assetConn,1,1
	rangeAsset = rsDB("rangeAsset")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeTotal FROM contact WHERE (lblVersion='13R' OR lblVersion='13O') AND groupCode > 0 AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", instConn,1,1
	rangeTotal = rsDB("rangeTotal") + rangeAsset
	rsDB.Close
	
'	Group 1 to 8999 inventories (Do for details and double check)
	rsDB.Open "SELECT COUNT(ID) AS asiUser FROM contact WHERE lblVersion='13R' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", instConn,1,1
	asiUser = rsDB("asiUser")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS oasiUser FROM contact WHERE lblVersion='13O' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", instConn,1,1
	oasiUser = rsDB("oasiUser")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetUser FROM contact WHERE ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", assetConn,1,1
	assetUser = rsDB("assetUser")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalUser FROM contact WHERE (lblVersion='13R' OR lblVersion='13O') AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", instConn,1,1
	totalUser = rsDB("totalUser") + assetUser
	rsDB.Close
	
'	Group 9000 to 9998 inventories - Administrative series
	rsDB.Open "SELECT COUNT(ID) AS asi9000 FROM contact WHERE lblVersion='13R' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", instConn,1,1
	asi9000 = rsDB("asi9000")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS oasi9000 FROM contact WHERE lblVersion='13O' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", instConn,1,1
	oasi9000 = rsDB("oasi9000")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS asset9000 FROM contact WHERE ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", assetConn,1,1
	asset9000 = rsDB("asset9000")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS total9000 FROM contact WHERE (lblVersion='13R' OR lblVersion='13O') AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", instConn,1,1
	total9000 = rsDB("total9000") + asset9000
	rsDB.Close
		
'	Group 9999 inventories
	rsDB.Open "SELECT COUNT(ID) AS asi9999 FROM contact WHERE lblVersion='13R' AND groupCode = 9999 AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", instConn,1,1
	asi9999 = rsDB("asi9999")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS oasi9999 FROM contact WHERE lblVersion='13O' AND groupCode = 9999 AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", instConn,1,1
	oasi9999 = rsDB("oasi9999")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS asset9999 FROM contact WHERE groupCode = 9999 AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", assetConn,1,1
	asset9999 = rsDB("asset9999")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS total9999 FROM contact WHERE (lblVersion='13R' OR lblVersion='13O') AND groupCode = 9999 AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", instConn,1,1
	total9999 = rsDB("total9999") + asset9999
	rsDB.Close

'	Group 1 to 9999 Composites
	rsDB.Open "SELECT COUNT(compositeID) AS rangeComAsi FROM composites WHERE groupCode > 0 AND (lblVersion='13G' OR lblVersion='13F' OR lblVersion='13M') AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", comConn,1,1
	rangeComAsi = rsDB("rangeComAsi")
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(compositeID) AS rangeComOasi FROM composites WHERE groupCode > 0 AND (lblVersion='13GO' OR lblVersion='13FO' OR lblVersion='13MO') AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", comConn,1,1
	rangeComOasi = rsDB("rangeComOasi")
	rsDB.Close
	
	rangeComAsset = 0
	rangeCom = rangeComAsi + rangeComOasi
	
'	DeActivated Group 1 to 9999 records
	rsDB.Open "SELECT COUNT(ID) AS rangeAsiDeActivated FROM contact WHERE lblVersion='13R' AND groupCode > 0 AND activeRecord=false AND (dateDeleted>=#" & startDate & "# AND dateDeleted<=#" & endDate & "#);", instConn,1,1
	rangeAsiDeActivated = rsDB("rangeAsiDeActivated")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeOasiDeActivated FROM contact WHERE lblVersion='13O' AND groupCode > 0 AND activeRecord=false AND (dateDeleted>=#" & startDate & "# AND dateDeleted<=#" & endDate & "#);", instConn,1,1
	rangeOasiDeActivated = rsDB("rangeOasiDeActivated")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeAssetDeActivated FROM contact WHERE activeRecord=false AND (dateDeleted>=#" & startDate & "# AND dateDeleted<=#" & endDate & "#);", assetConn,1,1
	rangeAssetDeActivated = rsDB("rangeAssetDeActivated")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeTotalDeActivated FROM contact WHERE (lblVersion='13R' OR lblVersion='13O') AND groupCode > 0 AND activeRecord=false AND (dateDeleted>=#" & startDate & "# AND dateDeleted<=#" & endDate & "#);", instConn,1,1
	rangeTotalDeActivated = rsDB("rangeTotalDeActivated")
	rsDB.Close
	
'	All Group 1 to 9999 records
	rsDB.Open "SELECT COUNT(ID) AS rangeAllAsi FROM contact WHERE groupCode > 0 AND (lblVersion='13R' OR lblVersion='13G' OR lblVersion='13F' OR lblVersion='13M') AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", instConn,1,1
	rangeAllAsi = rsDB("rangeAllAsi")
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS rangeAllOasi FROM contact WHERE groupCode > 0 AND (lblVersion='13O' OR lblVersion='13GO' OR lblVersion='13FO' OR lblVersion='13MO') AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", instConn,1,1
	rangeAllOasi = rsDB("rangeAllOasi")
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS rangeAllAsset FROM contact WHERE groupCode > 0 AND (dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "#);", assetConn,1,1
	rangeAllAsset = rsDB("rangeAllAsset")
	rsDB.Close
	rangeAllTotal = rangeAllAsi + rangeAllOasi + rangeAllAsset
	
	
	rangeGroupCodeTotal = 0

'	+++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	1/1/1980 till end of range
'	Group 1 to 9999 inventories (All)
	rsDB.Open "SELECT COUNT(ID) AS totalAsi FROM contact WHERE (lblVersion='13R') AND groupCode > 0 AND (dateAdded<=#" & endDate & "#);", instConn,1,1
	totalAsi = rsDB("totalAsi")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalOasi FROM contact WHERE (lblVersion='13O') AND groupCode > 0 AND (dateAdded<=#" & endDate & "#);", instConn,1,1
	totalOasi = rsDB("totalOasi")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAsset FROM contact WHERE groupCode > 0 AND (dateAdded<=#" & endDate & "#);", assetConn,1,1
	totalAsset = rsDB("totalAsset")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalTotal FROM contact WHERE (lblVersion='13R' OR lblVersion='13O') AND groupCode > 0 AND (dateAdded<=#" & endDate & "#);", instConn,1,1
	totalTotal = rsDB("totalTotal") + totalAsset
	rsDB.Close
		
'	Group 1 to 9999 Composites
	rsDB.Open "SELECT COUNT(ID) AS totalComAsi FROM contact WHERE groupCode > 0 AND (lblVersion='13G' OR lblVersion='13F' OR lblVersion='13M') AND (dateAdded<=#" & endDate & "#);", instConn,1,1
	totalComAsi = rsDB("totalComAsi")
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS totalComOasi FROM contact WHERE groupCode > 0 AND (lblVersion='13GO' OR lblVersion='13FO' OR lblVersion='13MO') AND (dateAdded<=#" & endDate & "#);", instConn,1,1
	totalComOasi = rsDB("totalComOasi")
	rsDB.Close
	
	totalComAsset = 0
	totalCom = totalComAsi + totalComOasi
	
'	DeActivated Group 1 to 9999 records
	rsDB.Open "SELECT COUNT(ID) AS totalAsiDeActivated FROM contact WHERE lblVersion='13R' AND groupCode > 0 AND activeRecord=false AND (dateDeleted<=#" & endDate & "#);", instConn,1,1
	totalAsiDeActivated = rsDB("totalAsiDeActivated")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalOasiDeActivated FROM contact WHERE lblVersion='13O' AND groupCode > 0 AND activeRecord=false AND (dateDeleted<=#" & endDate & "#);", instConn,1,1
	totalOasiDeActivated = rsDB("totalOasiDeActivated")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAssetDeActivated FROM contact WHERE activeRecord=false AND (dateDeleted<=#" & endDate & "#);", assetConn,1,1
	totalAssetDeActivated = rsDB("totalAssetDeActivated")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalTotalDeActivated FROM contact WHERE (lblVersion='13R' OR lblVersion='13O') AND groupCode > 0 AND activeRecord=false AND (dateDeleted<=#" & endDate & "#);", instConn,1,1
	totalTotalDeActivated = rsDB("totalTotalDeActivated") + totalAssetDeActivated
	rsDB.Close

'	All Group 1 to 9999 records
	rsDB.Open "SELECT COUNT(ID) AS totalRecordsAsi FROM contact WHERE groupCode > 0 AND (lblVersion='13R' OR lblVersion='13G' OR lblVersion='13F' OR lblVersion='13M') AND (dateAdded<=#" & endDate & "#);", instConn,1,1
	totalRecordsAsi = rsDB("totalRecordsAsi")
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS totalRecordsOasi FROM contact WHERE groupCode > 0 AND (lblVersion='13O' OR lblVersion='13GO' OR lblVersion='13FO' OR lblVersion='13MO') AND (dateAdded<=#" & endDate & "#);", instConn,1,1
	totalRecordsOasi = rsDB("totalRecordsOasi")
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS totalRecordsAsset FROM contact WHERE groupCode > 0 AND (dateAdded<=#" & endDate & "#);", assetConn,1,1
	totalRecordsAsset = rsDB("totalRecordsAsset")
	rsDB.Close
	totalRecordsTotal = totalRecordsAsi + totalRecordsOasi + totalRecordsAsset
	
'	All Records in the log.mdb info table
	rsDB.Open "SELECT COUNT(ID) AS infoTableCount FROM info WHERE ID > 0;", logConn,1,1
	infoTableCount = rsDB("infoTableCount")
	rsDB.Close
	totalGroupCodeTotal = infoTableCount
	
'	added/deleted records in the log.mdb info table
	rsDB.Open "SELECT DISTINCT COUNT(ID) AS rangeLogTotal FROM info WHERE ID > 0 AND ((dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "# AND activeRecord=true) OR (dateDeleted>=#" & startDate & "# AND dateDeleted<=#" & endDate & "# AND activeRecord=false));", logConn,1,1
	rangeLogTotal = rsDB("rangeLogTotal")
	rsDB.Close
	
'	+++++	common html blocks
	iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
	iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"
	
	htmlSpacers =			  "<tr class='tableHeading2'>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='15'><img src='" & getServerImageUrl() & "images/spacer.gif' width='15' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='" & emailTableWidth-335 & "'><img src='" & getServerImageUrl() & "images/spacer.gif' width='" & emailTableWidth-335 & "' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='75'><img src='" & getServerImageUrl() & "images/spacer.gif' width='75' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='75'><img src='" & getServerImageUrl() & "images/spacer.gif' width='75' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='75'><img src='" & getServerImageUrl() & "images/spacer.gif' width='75' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='75'><img src='" & getServerImageUrl() & "images/spacer.gif' width='75' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='20'><img src='" & getServerImageUrl() & "images/spacer.gif' width='20' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "</tr>" & chr(10)
	
	htmlColumns = htmlColumns & "<tr>" & chr(10)
	htmlColumns = htmlColumns & "  <td height='18' colspan='" & emailColSpan-5 & "'><img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<b><!--XXtitleXX--></b>&nbsp;</td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>ASI<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>OASI<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>ASSET<img src='" & getServerImageUrl() & "images/spacer.gif' width='1' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>Total<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td></td>" & chr(10)
	htmlColumns = htmlColumns & "</tr>" & chr(10)
	
	htmlDivSpacer =			  "<tr><td colspan='" & emailColSpan & "'>"
	htmlDivSpacer = htmlDivSpacer & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td></tr>" & chr(10)
	
	extraCssHtml = "<style>.headings {	color: #006699;	background-color: ffffff; text-decoration: underline; font-size: 12px; font-family: Arial, Helvetica; font-weight: bold; }</style>"

	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_reports.gif' width='18' height='18' border='0'>"
	pageInfoHtml = "This report lists "

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
	function setMonths(subMonth,subEndDay) {
		var theForm = document.reportForm
		
		theForm.startDay.value=1;
		theForm.endDay.value=subEndDay;
		theForm.startMonth.options[subMonth].selected = true;
		theForm.endMonth.options[subMonth].selected = true;
		theForm.submit();
		}
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 320px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 320px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 120px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.dayTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 24px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.yearTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 34px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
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
	reportPageTitle = extraCssHtml
	reportPageTitle = reportPageTitle & "<tr class='heading1'>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td height='26' colspan='" & emailColSpan-1 & "'>" & basePageTitle & pageTitle & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td align='right'>" & pageIconHtml & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "</tr>" & chr(10)
	reportPageTitle = getBlockHtmlOpenTable(emailTableWidth,"tableStyle1a") & reportPageTitle & getBlockHtmlCloseTable()' & "&nbsp;"
		
	autoEmailSubject = "Your ASI " & pageTitle & " report"
'	autoEmailSubject = " leads from " & companyName & " from " & startDate & " to " & endDate' Application("companyName") & 
	
	dateRangeHtml =	" between " & weekdayName(weekday(startDate)) & " " & monthName(month(startDate)) & " " & day(startDate) & ", " & year(startDate)
	dateRangeHtml = dateRangeHtml & " and " & weekdayName(weekday(endDate)) & " " & monthName(month(endDate)) & " " & day(endDate) & ", " & year(endDate)

	completeReportPage = "" ' reset.  Will contain all report data in html form
	block1Data = "" ' Lead accounts
	block2Data = "" ' Data capture forms used
	block3Data = "" ' Not used
	
'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block1Data, Inventories in date range
	block1Data = ""
	block1Data = block1Data & "<tr>" & chr(10)
	block1Data = block1Data & "  <td height='22' colspan='" & emailColSpan & "'>"
	block1Data = block1Data & "Activity from " & dateRangeHtml
	block1Data = block1Data & "  </td></tr>" & chr(10)
	
'	block1Data = block1Data & replace(htmlColumns,"<!--XXtitleXX-->","Inventory Details")
'	block1Data = block1Data & replace(htmlColumns,"<!--XXtitleXX-->","ASI's & OASI's in date range")
	block1Data = block1Data & replace(htmlColumns,"<!--XXtitleXX-->","Inventories " & startDate & " to " & endDate)

'	Groups 1 to 8999	
	block1Data = block1Data & "<tr bgColor='#ffffff'>" & chr(10)
	block1Data = block1Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td>Group 1 to 8999 Inventories added</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & addComma(asiUser) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & addComma(oasiUser) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & addComma(assetUser) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & addComma(totalUser) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "</tr>" & chr(10)
'	Groups 9000 to 9998 (Admin series)
	block1Data = block1Data & "<tr bgColor='#ffffff'>" & chr(10)
	block1Data = block1Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td>Group 9000 to 9998 Inventories added</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & addComma(asi9000) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & addComma(oasi9000) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & addComma(asset9000) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & addComma(total9000) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "</tr>" & chr(10)
'	Group 9999 (Web visitors)
	block1Data = block1Data & "<tr bgColor='#ffffff'>" & chr(10)
	block1Data = block1Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td>Group 9999 Inventories added</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & addComma(asi9999) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & addComma(oasi9999) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & addComma(asset9999) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & addComma(total9999) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "</tr>" & chr(10)
'	Group 1 to 9999 Composites
'	block1Data = block1Data & "<tr bgColor='#ffffff'>" & chr(10)
'	block1Data = block1Data & "  <td height='20'>&nbsp;</td>" & chr(10)
'	block1Data = block1Data & "  <td>Group Composites added</td>" & chr(10)
'	block1Data = block1Data & "  <td align='right'>" & addComma(rangeComAsi) & "&nbsp;</td>" & chr(10)
'	block1Data = block1Data & "  <td align='right'>" & addComma(rangeComOasi) & "&nbsp;</td>" & chr(10)
'	block1Data = block1Data & "  <td align='right'>" & addComma(rangeComAsset) & "&nbsp;</td>" & chr(10)
'	block1Data = block1Data & "  <td align='right'>" & addComma(rangeCom) & "&nbsp;</td>" & chr(10)
'	block1Data = block1Data & "  <td>&nbsp;</td>" & chr(10)
'	block1Data = block1Data & "</tr>" & chr(10)
'	DeActivated Group 1 to 9999 Inventories
	block1Data = block1Data & "<tr bgColor='#ffffff'>" & chr(10)
	block1Data = block1Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td>De-activated records</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>-" & addComma(rangeAsiDeActivated) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>-" & addComma(rangeOasiDeActivated) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>-" & addComma(rangeAssetDeActivated) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>-" & addComma(rangeTotalDeActivated) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "</tr>" & chr(10)
		
	rangeAsiTotal = asiUser+asi9000+asi9999-rangeAsiDeActivated
	rangeOasiTotal = oasiUser+oasi9000+oasi9999-rangeOasiDeActivated
	rangeAssetTotal = assetUser+asset9000+asset9999-rangeAssetDeActivated
	rangeTotalTotal = totalUser+total9000+total9999-rangeTotalDeActivated
	
	check1 = false
	check2 = false
	check3 = false
	check4 = false
	if rangeAllAsi-rangeAsiDeActivated = rangeAsiTotal then check1 = true
	if rangeAllOasi-rangeOasiDeActivated = rangeOasiTotal then check2 = true
	if rangeAllAsset-rangeAssetDeActivated = rangeAssetTotal then check3 = true
	if rangeAllTotal-rangeTotalDeActivated = rangeTotalTotal then check4 = true
	check1Status = iconCheck
	if not check1 or not check2 or not check3 or not check4 then check1Status = iconEx
	
'	Total Group 1 to 9999 Records
	block1Data = block1Data & "<tr bgColor='#eeeeee'>" & chr(10)
	block1Data = block1Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td>Total Inventory activity</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & showCheck(rangeAsiTotal,check1) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & showCheck(rangeOasiTotal,check2) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & showCheck(rangeAssetTotal,check3) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td align='right'>" & showCheck(rangeTotalTotal,check4) & "&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td>" & check1Status & "</td>" & chr(10)
	block1Data = block1Data & "</tr>" & chr(10)

'	Assemble block1 table
	block1Data = getBlockHtmlOpenTable(emailTableWidth,"") & htmlSpacers & block1Data & getBlockHtmlCloseTable()' & "&nbsp;"


'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block2Data, all Inventories
	block2Data = replace(htmlColumns,"<!--XXtitleXX-->","Inventories 1/1/1980 to " & endDate) ' ASI, OASI, Totals

'	Groups 1 to 9999 (All)
'	block2Data = block2Data & "<tr bgColor='#ffffff'>" & chr(10)
'	block2Data = block2Data & "  <td height='20'>&nbsp;</td>" & chr(10)
'	block2Data = block2Data & "  <td>Total Inventories (13R,13O,13A)</td>" & chr(10)
'	block2Data = block2Data & "  <td align='right'>" & addComma(totalAsi) & "&nbsp;</td>" & chr(10)
'	block2Data = block2Data & "  <td align='right'>" & addComma(totalOasi) & "&nbsp;</td>" & chr(10)
'	block2Data = block2Data & "  <td align='right'>" & addComma(totalAsset) & "&nbsp;</td>" & chr(10)
'	block2Data = block2Data & "  <td align='right'>" & addComma(totalTotal) & "&nbsp;</td>" & chr(10)
'	block2Data = block2Data & "  <td>&nbsp;</td>" & chr(10)
'	block2Data = block2Data & "</tr>" & chr(10)
'	Group 1 to 9999 Composites
'	block2Data = block2Data & "<tr bgColor='#ffffff'>" & chr(10)
'	block2Data = block2Data & "  <td height='20'>&nbsp;</td>" & chr(10)
'	block2Data = block2Data & "  <td>Total Group Composites</td>" & chr(10)
'	block2Data = block2Data & "  <td align='right'>" & addComma(totalComAsi) & "&nbsp;</td>" & chr(10)
'	block2Data = block2Data & "  <td align='right'>" & addComma(totalComOasi) & "&nbsp;</td>" & chr(10)
'	block2Data = block2Data & "  <td align='right'>" & addComma(totalComAsset) & "&nbsp;</td>" & chr(10)
'	block2Data = block2Data & "  <td align='right'>" & addComma(totalCom) & "&nbsp;</td>" & chr(10)
'	block2Data = block2Data & "  <td>&nbsp;</td>" & chr(10)
'	block2Data = block2Data & "</tr>" & chr(10)
		
	totalAsiTotal = totalAsi+totalComAsi-totalAsiDeActivated
	totalOasiTotal = totalOasi+totalComOasi-totalOasiDeActivated
	totalAssetTotal = totalAsset+totalComAsset-totalAssetDeActivated
	totalTotalTotal = totalTotal+totalCom-totalTotalDeActivated
	
	check1 = false
	check2 = false
	check3 = false
	check4 = false
	if totalRecordsAsi-totalAsiDeActivated = totalAsiTotal then check1 = true
	if totalRecordsOasi-totalOasiDeActivated = totalOasiTotal then check2 = true
	if totalRecordsAsset-totalAssetDeActivated = totalAssetTotal then check3 = true
	if totalRecordsTotal-totalTotalDeActivated = totalTotalTotal then check4 = true
	check1Status = iconCheck
	if not check1 or not check2 or not check3 or not check4 then check1Status = iconEx
	
'	Active Group 1 to 9999 Records
	block2Data = block2Data & "<tr bgColor='#eeeeee'>" & chr(10)
	block2Data = block2Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td>Total Active Inventory Records</td>" & chr(10)
	block2Data = block2Data & "  <td align='right'>" & showCheck(totalAsiTotal,check1) & "&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td align='right'>" & showCheck(totalOasiTotal,check2) & "&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td align='right'>" & showCheck(totalAssetTotal,check3) & "&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td align='right'>" & showCheck(totalTotalTotal,check4) & "&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td>" & check1Status & "</td>" & chr(10)
	block2Data = block2Data & "</tr>" & chr(10)

'	DeActivated Group 1 to 9999 Inventories
	block2Data = block2Data & "<tr bgColor='#ffffff'>" & chr(10)
	block2Data = block2Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td>De-activated records</td>" & chr(10)
	block2Data = block2Data & "  <td align='right'>" & addComma(totalAsiDeActivated) & "&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td align='right'>" & addComma(totalOasiDeActivated) & "&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td align='right'>" & addComma(totalAssetDeActivated) & "&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td align='right'>" & addComma(totalTotalDeActivated) & "&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td>&nbsp;</td>" & chr(10)
	block2Data = block2Data & "</tr>" & chr(10)
'	Total Inventory Records
	block2Data = block2Data & "<tr bgColor='#eeeeee'>" & chr(10)
	block2Data = block2Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td>Total Inventory Records</td>" & chr(10)
	block2Data = block2Data & "  <td align='right'>" & addComma(totalRecordsASI) & "&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td align='right'>" & addComma(totalRecordsOasi) & "&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td align='right'>" & addComma(totalRecordsAsset) & "&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td align='right'>" & addComma(totalRecordsTotal) & "&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td>&nbsp;</td>" & chr(10)
	block2Data = block2Data & "</tr>" & chr(10)
	
'	Assemble block2 table
	block2Data = getBlockHtmlOpenTable(emailTableWidth,"") & htmlSpacers & block2Data & getBlockHtmlCloseTable()' & "&nbsp;"


'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block3Data, Look for instruments.txt file in results/dblog/
	block3Data = ""
	
'	+++++	find instruments.txt file in results/dblog/ folder
	if Request.QueryString("week") = "last" then

		block3Data = block3Data & replace(htmlColumns,"<!--XXtitleXX-->","Inventory Data Validation")
		
		set fs = CreateObject("Scripting.FileSystemObject")
		if fs.fileExists(serverLogFileName) then

			set f = fs.OpenTextFile( serverLogFileName , 1 )' ForReading = 1, ForWriting = 2, ForAppending = 8
			do while not f.atEndOfStream ' get last line in file
				lastLine = f.readLine
				if left(lastLine,len(cStr(endDate-7))) = cStr(endDate-7) then exit do
			loop
			set f = nothing
			
			fieldCount = 6
			dim logArray
			logArray = split(lastLine,",",fieldCount,1)
'			0=endDate
'			1=totalAsiTotal
'			2=totalOasiTotal
'			3=totalAssetTotal
'			4=totalTotalTotal
'			5=totalGroupCodeTotal -  to be used in a later routine

			if uBound(logArray) = fieldCount-1 then ' array starts at 0
				if isDate(logArray(0)) then
					if cDate(logArray(0)) = cDate(endDate-7) then ' ok
'						Replace log 'total' with sum of ASI,OASI, and ASSET inventories
						logArray(4) = cDbl(logArray(1)) + cDbl(logArray(2)) + cDbl(logArray(3))
'						Records totals up to startWeek
						block3Data = block3Data & "<tr bgColor='#ffffff'>" & chr(10)
						block3Data = block3Data & "  <td height='20'>&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td>Instruments.txt log file " & logArray(0) & "</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & addComma(logArray(1)) & "&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & addComma(logArray(2)) & "&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & addComma(logArray(3)) & "&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & addComma(logArray(4)) & "&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td>&nbsp;</td>" & chr(10)
						block3Data = block3Data & "</tr>" & chr(10)
'						Recent activity
						block3Data = block3Data & "<tr bgColor='#ffffff'>" & chr(10)
						block3Data = block3Data & "  <td height='20'>&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td>" & startDate & " to " & endDate & " activity</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & addComma(rangeAsiTotal) & "&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & addComma(rangeOasiTotal) & "&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & addComma(rangeAssetTotal) & "&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & addComma(rangeTotalTotal) & "&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td>&nbsp;</td>" & chr(10)
						block3Data = block3Data & "</tr>" & chr(10)

						validateAsiTotal = logArray(1) + rangeAsiTotal
						validateOasiTotal = logArray(2) + rangeOasiTotal
						validateAssetTotal = logArray(3) + rangeAssetTotal
						validateTotalTotal = logArray(4) + rangeTotalTotal
	
						check1 = false
						check2 = false
						check3 = false
						check4 = false
						if totalAsiTotal = validateAsiTotal then check1 = true
						if totalOasiTotal = validateOasiTotal then check2 = true
						if totalAssetTotal = validateAssetTotal then check3 = true
						if totalTotalTotal = validateTotalTotal then check4 = true
						check1Status = iconCheck
						if not check1 or not check2 or not check3 or not check4 then check1Status = iconEx
				
'						Validated records
						block3Data = block3Data & "<tr bgColor='#eeeeee'>" & chr(10)
						block3Data = block3Data & "  <td height='20'>&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td>Validated Inventory records</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & showCheck(validateAsiTotal,check1) & "&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & showCheck(validateOasiTotal,check2) & "&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & showCheck(validateAssetTotal,check3) & "&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td align='right' style='background-color:#cccccc; border:#333333 solid 1px;'>" & showCheck(validateTotalTotal,check4) & "&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td>" & check1Status & "</td>" & chr(10)
						block3Data = block3Data & "</tr>" & chr(10)							
						
						block3Data = block3Data & addNote(check4,"The Validated Inventory records count (" & validateTotalTotal & ") should match the Total Active Inventory Records (" & totalTotalTotal & ")",emailColSpan)
						
						else
							block3Info = block3Info & "<font color='#990000'>The date in the text file does not match the start date:</font><br>Log entry date=" & logArray(0) & "<br>Start date=" & startDate
					end if ' logArray(0) = startDate
					else
						block3Info = block3Info & "<font color='#990000'>Item 1 in the text file list is not a valid date:</font><br>logArray(0)=" & logArray(0) & "<br>lastLine=" & lastLine
				end if ' isDate(logArray)
				else
					block3Info = block3Info & "<font color='#990000'>The text line is not valid:</font><br>lastLine=" & lastLine
			end if ' uBound(logArray) = fieldCount-1
			else ' no log file found
				block3Info = "<font color='#990000'>The Log file could not be found:</font><br>" & serverLogFileName
				block3Info = block3Info & "<br>A new " & serverLogFileName & " has been created"
				
				set f = fs.OpenTextFile( serverLogFileName , 2, true )' ForReading = 1, ForWriting = 2, ForAppending = 8
				f.writeLine("0=endDate,1=totalAsiTotal,2=totalOasiTotal,3=totalAssetTotal,4=totalTotalTotal,5=totalGroupCodeTotal")
				f.writeLine(endDate-7 & ",0,0,0,0,0")
				set f = nothing
			
		end if ' fs.fileExists(serverLogFilePath)

		set fs = nothing
		
		block3Info = "<tr><td></td><td height='22' colspan='" & emailColSpan-1 & "'>" & block3Info & "</td></tr>" & chr(10)
	
'		Assemble block3 table
		block3Data = getBlockHtmlOpenTable(emailTableWidth,"") & htmlSpacers & block3Data & block3Info & getBlockHtmlCloseTable()' & "&nbsp;"


'		++++++++++++++++++++++++++++++++++++++++
'		+++++	Create block4Data, Log info
		block4Data = replace(htmlColumns,"<!--XXtitleXX-->","Log Data Validation") ' Log Totals
		block4Data = replace(block4Data,"ASSET","")
		block4Data = replace(block4Data,"OASI","")
		block4Data = replace(block4Data,"ASI","")

'		All group log entries
		block4Data = block4Data & "<tr bgColor='#ffffff'>" & chr(10)
		block4Data = block4Data & "  <td height='20'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td>Instruments.txt log file " & logArray(0) & "</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>" & addComma(logArray(5)) & "&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "</tr>" & chr(10)
'		Recent activity
		block4Data = block4Data & "<tr bgColor='#ffffff'>" & chr(10)
		block4Data = block4Data & "  <td height='20'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td>" & startDate & " to " & endDate & " activity</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>" & addComma(rangeLogTotal) & "&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "</tr>" & chr(10)
		
		validateLogTotal = logArray(5) + rangeLogTotal
	
		check1 = false
		if totalGroupCodeTotal = validateLogTotal then check1 = true
		check1Status = iconCheck
		if not check1 then check1Status = iconEx
				
'		Validated records
		block4Data = block4Data & "<tr bgColor='#eeeeee'>" & chr(10)
		block4Data = block4Data & "  <td height='20'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td>Validated Log records</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right' style='background-color:#cccccc; border:#333333 solid 1px;'>" & showCheck(validateLogTotal,check1) & "&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td>" & check1Status & "</td>" & chr(10)
		block4Data = block4Data & "</tr>" & chr(10)							
						
		block4Data = block4Data & addNote(check1,"The Validated Log records count (" & validateLogTotal & ") should match the Total Group Log entries (" & totalGroupCodeTotal & ")",emailColSpan)

'		All group log entries
	'	block4Data = block4Data & "<tr bgColor='#ffffff'>" & chr(10)
	'	block4Data = block4Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	'	block4Data = block4Data & "  <td>Total Group Log Entries</td>" & chr(10)
	'	block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
	'	block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
	'	block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
	'	block4Data = block4Data & "  <td align='right'>" & addComma(totalGroupCodeTotal) & "&nbsp;</td>" & chr(10)
	'	block4Data = block4Data & "  <td>&nbsp;</td>" & chr(10)
	'	block4Data = block4Data & "</tr>" & chr(10)
	
'		Assemble block4 table
		block4Data = getBlockHtmlOpenTable(emailTableWidth,"") & htmlSpacers & block4Data & block3Info & getBlockHtmlCloseTable()' & "&nbsp;"

	end if ' Request.QueryString("week") = "last" then
	
	
'	+++++++++++++++++++++++++++++++++++++++
'	+++++	Create report options form html for admin page
	reportFormOpenHtml =					  "<form method='post' action='" & frameName & ".asp?week=" & Request.QueryString("week") & "&month=" & Request.QueryString("month") & "&year=" & Request.QueryString("year") & "' name='reportForm' id='reportForm'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='formSubmitted' value='true'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='ID' value='" & ID & "'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='newDates' value='true'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='emailReport' value='false'>" & chr(10)
	
	reportFormCloseHtml = "</form>" & chr(10)
	
'	+++++	Create new date range form html for admin page
	startMonthHtml = getMonths("startMonth",month(startDate)) ' ssi/functions_leads.asp
	startDayHtml = "<input type='text' class='dayTextFormat' name='startDay' value='" & day(startDate) & "'>"
	startYearHtml = "<input type='text' class='yearTextFormat' name='startYear' value='" & year(startDate) & "'>"
	
	endMonthHtml = getMonths("endMonth",month(endDate)) ' ssi/functions_leads.asp
	endDayHtml = "<input type='text' class='dayTextFormat' name='endDay' value='" & day(endDate) & "'>"
	endYearHtml = "<input type='text' class='yearTextFormat' name='endYear' value='" & year(endDate) & "'>"

	newDateTextHtml =					"<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;To make a report for a different time period change the dates then <a href='javascript:document.reportForm.submit();' class='linkMed'>create a new report</a>."
	
	newDateTextHtml = newDateTextHtml & "<br><img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='18'>&nbsp;Date range:&nbsp;" & startMonthHtml & " " & startDayHtml & ", " & startYearHtml
	newDateTextHtml = newDateTextHtml & " to " & endMonthHtml & " " & endDayHtml & ", " & endYearHtml
	
	newDateFormHtml =					"<tr>" & chr(10)
	newDateFormHtml = newDateFormHtml & "  <td colspan='" & colSpan & "'>" & newDateTextHtml & "</td>" & chr(10)
	newDateFormHtml = newDateFormHtml & "</tr>" & chr(10)
	
	newDateFormHtml =newDateFormHtml & "<tr>" & chr(10)
	newDateFormHtml = newDateFormHtml & "  <td colspan='" & colSpan & "' align='center'>|  "
	for c = 1 to 12
		newDateFormHtml = newDateFormHtml & "<a href='javascript:setMonths(" & c & "," & day(dateSerial(year(date()),c+1,0)) & ");' class='linkSmall'>" & monthName(c,1) & "</a>  |  "
	next
	newDateFormHtml = newDateFormHtml & "</td></tr>" & chr(10)
	
	newDateFormHtml = newDateFormHtml' & getBlockCrLfHtml(colSpan)
	
'	+++++	Create email report to an address form html for admin page
	emailFormHtml = makeEmailFormHtml(ID,frameName,emailColSpan,singleEmail,singleEmailSubject,singleEmailBody) ' functions_formatting

'	+++++++++++++++++++++++++++++
'	+++++	Create html for all pages
	completeReportPage = block1Data & block2Data & block3Data & block4Data
	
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
'			call sendEmail(application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting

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
	
	if autoCreate and Request.QueryString("week") = "last" then ' do scheduled task 
'		update instruments.txt log file
'		Auto email report to adminEmail

'		if weekDay(date()) = 1 then ' 2=monday
			set fs = CreateObject("Scripting.FileSystemObject")
			
			logDate = "1/1/1900"
			if fs.fileExists(serverLogFileName) then ' get last entry - verify no duplicate will be made
			
				set f = fs.OpenTextFile( serverLogFileName , 1 )' ForReading = 1, ForWriting = 2, ForAppending = 8
				do while not f.atEndOfStream ' get last line in file
					lastLine = f.readLine
				loop
				set f = nothing
			
				if inStr(lastLine,",") > 1 then 
					logDate = left(lastLine,inStr(lastLine,",")-1)
					if not isDate(logDate) then logDate = "1/1/1900"
				end if

			end if ' fs.fileExists(serverLogFileName)
			
			if cDate(logDate) <> endDate then ' add info to log
				set f = fs.OpenTextFile( serverLogFileName , 8 ,true )' ForReading = 1, ForWriting = 2, ForAppending = 8
				f.writeline(endDate & "," & totalAsiTotal & "," & totalOasiTotal & "," & totalAssetTotal & "," & totalTotalTotal & "," & totalGroupCodeTotal)
			end if ' cDate(logDate) <> endDate
			
			set f = nothing
			set fs = nothing
			
'		end if ' weekDay(date()) = 2 
	
'		+++++	Assemble page to email
		autoEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & completeReportPage & getBlockHtmlFooter()
'		autoEmailMessage = getBlockHtmlHead() & addFrame(getBlockHtmlOpenTable(emailTableWidth,"") & completeReportPage & getBlockHtmlCloseTable(),emailTableWidth,"#eeeeee",true) & getBlockHtmlFooter()
'		Response.Write ( autoEmailMessage )

'		+++++	Email copy of report to the site owner and admin
	'	call sendEmail(application("mainEmail"), Application("adminEmail"),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
		call sendEmail(application("adminEmail"), Application("mainEmail2"),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting

		Response.Write("Activity report created") ' scheduled task run response message

		else ' display page in browser with extra report options 
			Response.Write(reportPageTitle & completeReportPage & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & newDateFormHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())
'			Response.Write(addFrame( completeReportPage,emailTableWidth,"#eeeeee",false) & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & newDateFormHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())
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

<%
	function addNote(subTrueFalse,subText,subColSpan)
		addNote = ""
		if not subTrueFalse and subText <> "" then ' add highlited text
			addNote = "<tr><td></td>" & chr (10)
			addNote = addNote & "<td colspan='" & subColSpan-1 & "' class='fontSmall'><font color='#990000'>&nbsp;&nbsp;("
			addNote = addNote & subText
			addNote = addNote & ")</font></td></tr>" & chr(10)
		end if
	end function

	function addComma(subValue)
		if isNumeric(subValue) then
			if subValue = "" then subValue = 0
			addComma = formatNumber(subValue,0,-1,-1)
			else
				addComma = "N/A"
		end if
	end function
	
	function showCheck(subValue,subOK)
		if isNumeric(subValue) then
			showCheck = formatNumber(subValue,0,0,-1)
			if subValue = 0 then showCheck = 0
			else
				showCheck = "N/A"
		end if
		if subOK then ' green
			showCheck = "<font color='#009900'>" & showCheck & "</font>"
			else ' red - not validated
				showCheck = "<font color='#990000'>" & showCheck & "</font>"
		end if
	end function
	
'	From H1 <!--#include virtual='/ssi/functions_leads.asp'-->
	function getMonths(fieldName,selectedField) ' 4/29/5
		if selectedField = "" or isNull(selectedField) then selectedField = 0
		selectedField = cInt(selectedField)

		getMonths = "<select class='editFormSelectFieldFormat' name='" & fieldName & "'>" ' & chr(10)
		getMonths = getMonths & "<option value=''>- Month</option>" ' & chr(10)
	
		for c = 1 to 12			
			getMonths = getMonths & "<option value='" & c & "'"
			if c = selectedField then getMonths = getMonths & " selected"
			getMonths = getMonths & ">" & monthName(c) & "</option>" ' & chr(10)
		next
		
		getMonths = getMonths & "</select>" ' & chr(10))
	end function
	
	
	set rsDB = nothing
%>