<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com
'	Component ver 1.1 H1 5/4/2006

	Response.Buffer = true
	Server.ScriptTimeout = 10800
	
'	This page is created as an ASP variable which allows these functions:
'	1)	Page create through the autoCreate server scheduled task:
'		(page data assembled and emailed automatically)
'	2)	Page viewed by administrator:
'		(page data assembled and displayed with search and email options)
'	3)	Page emailed by administrator:
'		(page data assembled, extra text added, emailed and then display page with status message and search and email options)

'	Set this page as a scheduled task to run sunday mornings at 1:00 am

	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
	response.end 'jwtemp until file is used
	autoCreate = true ' use true for testing
	urlWeek = "last"

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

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

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 120px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.dayTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 24px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.yearTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 34px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background="../images/background.gif" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->
	
<%
'	+++++	Define page vars
	frameName = "jw_make_db_activity_file"
	tableWidth = 800
	colSpan = 3
	
	emailTableWidth = 800
	emailColSpan = 12

	pageTitle = "Database Activity File Creation"
	basePageTitle = "<a href='reports.asp' class='linkHeading'>Reports:</a>&nbsp;"

	serverLogFileName = server.MapPath("/results/dblog/instruments.txt")

'	+++++	Set default date range variables
'	Find current week (Sunday - Saturday) as default
'   First startDate=9/10/2006
'   First endDate=9/16/2006
'   First startDate=12/30/1979
'   First endDate=1/5/1980

	set rsDB = Server.CreateObject("ADODB.Recordset")

	set rsDBfunction2 = Server.CreateObject("ADODB.Recordset")
	subSQL = "SELECT groupCode FROM info WHERE groupTypeID=2 GROUP BY groupCode" 'get all groups that are 360's
	rsDBfunction2.open subSQL, logConn,0,1
	groupList360 = ""
	while not rsDBfunction2.eof
		if groupList360 <> "" then groupList360 = groupList360 & ";" 'add separator
		groupList360 = groupList360 & rsDBfunction2("groupCode") 'add group code
		rsDBfunction2.movenext
	wend
	rsDBfunction2.close
	set rsDBfunction2 = nothing

	set rsDBfunction2 = Server.CreateObject("ADODB.Recordset")
	subSQL = "SELECT groupCode FROM contact INNER JOIN demog ON contact.ID=demog.ID WHERE (lblVersion='13EM' OR lblVersion='13EF') group by groupCode"
	rsDBfunction2.open subSQL, instConn,0,1
	dim test360
	test360 = ""
	if groupList360 <> "" then test360 = groupList360 & ";" 'add separator
	while not rsDBfunction2.eof
		if inStr(test360,rsDBfunction2("groupCode") & ";") = 0 then
			if groupList360 <> "" then groupList360 = groupList360 & ";" 'add separator
			groupList360 = groupList360 & rsDBfunction2("groupCode") 'add group code
			test360 = test360 & rsDBfunction2("groupCode") & ";"
		end if
		rsDBfunction2.movenext
	wend
	rsDBfunction2.close
	set rsDBfunction2 = nothing
	
	if urlWeek = "last" then
		actStartDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+1) ' (Sunday - Saturday) as default
		actEndDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+7)
	end if
	'response.write "<br>startdate=" & actStartDate & ", enddate=" & actEndDate:response.end 'jwtest
	startDate = dateSerial(1979,12,30)-7
		
	'create results file
	response.write "<br><font color='#990000'>Creating Log file:</font><br>" & serverLogFileName
	tempStartDate = cDate(startDate+7)
	tempEndDate = cDate(tempStartDate+6)
	set fs = CreateObject("Scripting.FileSystemObject")
	set f = fs.OpenTextFile( serverLogFileName , 2, true )' ForReading = 1, ForWriting = 2, ForAppending = 8
	f.writeLine("0=endDate,1=totalAsiTotal,2=totalOasiTotal,3=totalAspAsiTotal,4=totalAspOasiTotal,5=totalAssetTotal,6=totalTaskAssetTotal,7=totalPosAssetTotal,8=totalAsiTotal360,9=totalAspAsiTotal360,10=totalTotalTotal,11=totalGroupCodeTotal")
	f.writeLine(tempEndDate-7 & ",0,0,0,0,0,0,0,0,0,0,0")
	set f = nothing
	set fs = nothing
	response.write "<br>A new log file, " & serverLogFileName & ", has been created"
	startDate = cDate(startDate)

	do
		startDate = DateAdd("d",7,startDate)
		endDate = DateAdd("d",6,startDate)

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

	'	+++++++++++++++++++++++++++++++++++++++++++++++++++
	'	+++++	Date range used
	'	Group 1 to 9999 inventories
		rsDB.Open "SELECT COUNT(ID) AS rangeAsi FROM contact WHERE (lblVersion='13R') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		rangeAsi = rsDB("rangeAsi")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS rangeOasi FROM contact WHERE (lblVersion='13O') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		rangeOasi = rsDB("rangeOasi")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS rangeAspAsi FROM contact WHERE (lblVersion='13AR') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		rangeAspAsi = rsDB("rangeAspAsi")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS rangeAspOasi FROM contact WHERE (lblVersion='13AO') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		rangeAspOasi = rsDB("rangeAspOasi")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS rangeAsset FROM contact WHERE (lblVersion='13A') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		rangeAsset = rsDB("rangeAsset")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS rangeTaskAsset FROM contact WHERE (lblVersion='13TA') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		rangeTaskAsset = rsDB("rangeTaskAsset")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS rangePosAsset FROM contact WHERE (lblVersion='13PA') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		rangePosAsset = rsDB("rangePosAsset")
		rsDB.Close
		rangeAsi360 = getPeriodEvaluatorCount(startDate, endDate, 0, "", 0, 1, groupList360)
		rangeAspAsi360 = getPeriodAspEvaluatorCount(startDate, endDate, 0, "", 0, 1, groupListAsp360)
		rsDB.Open "SELECT COUNT(ID) AS rangeTotal FROM contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		rangeTotal = rsDB("rangeTotal") + rangeAsset + rangeTaskAsset + rangePosAsset + rangeAsi360 + rangeAspAsi360
		rsDB.Close
		
	'	Group 1 to 8999 inventories (Do for details and double check)
		rsDB.Open "SELECT COUNT(ID) AS asiUser FROM contact WHERE lblVersion='13R' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		asiUser = rsDB("asiUser")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS oasiUser FROM contact WHERE lblVersion='13O' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		oasiUser = rsDB("oasiUser")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS aspAsiUser FROM contact WHERE lblVersion='13AR' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		aspAsiUser = rsDB("aspAsiUser")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS aspOasiUser FROM contact WHERE lblVersion='13AO' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		aspOasiUser = rsDB("aspOasiUser")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS assetUser FROM contact WHERE lblVersion='13A' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		assetUser = rsDB("assetUser")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS assetTaskUser FROM contact WHERE lblVersion='13TA' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		assetTaskUser = rsDB("assetTaskUser")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS assetPosUser FROM contact WHERE lblVersion='13PA' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		assetPosUser = rsDB("assetPosUser")
		rsDB.Close
		asiUser360 = getPeriodEvaluatorCount(startDate, endDate, 0, 9000, 0, 1, groupList360)
		aspAsiUser360 = getPeriodAspEvaluatorCount(startDate, endDate, 0, 9000, 0, 1, groupListAsp360)
		rsDB.Open "SELECT COUNT(ID) AS totalUser FROM contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		totalUser = rsDB("totalUser") + assetUser + assetTaskUser + assetPosUser + asiUser360 + aspAsiUser360
		rsDB.Close
		
	'	Group 9000 to 9998 inventories - Administrative series
		rsDB.Open "SELECT COUNT(ID) AS asi9000 FROM contact WHERE lblVersion='13R' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		asi9000 = rsDB("asi9000")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS oasi9000 FROM contact WHERE lblVersion='13O' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		oasi9000 = rsDB("oasi9000")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS aspAsi9000 FROM contact WHERE lblVersion='13AR' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		aspAsi9000 = rsDB("aspAsi9000")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS aspOasi9000 FROM contact WHERE lblVersion='13AO' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		aspOasi9000 = rsDB("aspOasi9000")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS asset9000 FROM contact WHERE lblVersion='13A' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		asset9000 = rsDB("asset9000")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS assetTask9000 FROM contact WHERE lblVersion='13TA' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		assetTask9000 = rsDB("assetTask9000")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS assetPos9000 FROM contact WHERE lblVersion='13PA' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		assetPos9000 = rsDB("assetPos9000")
		rsDB.Close
		asi9000_360 = getPeriodEvaluatorCount(startDate, endDate, 8999, 9999, 0, 1, groupList360)
		aspAsi9000_360 = getPeriodAspEvaluatorCount(startDate, endDate, 8999, 9999, 0, 1, groupListAsp360)
		rsDB.Open "SELECT COUNT(ID) AS total9000 FROM contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		total9000 = rsDB("total9000") + asset9000 + assetTask9000 + assetPos9000 + asi9000_360 + aspAsi9000_360
		rsDB.Close
			
	'	Group 9999 inventories
		rsDB.Open "SELECT COUNT(ID) AS asi9999 FROM contact WHERE lblVersion='13R' AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		asi9999 = rsDB("asi9999")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS oasi9999 FROM contact WHERE lblVersion='13O' AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		oasi9999 = rsDB("oasi9999")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS aspAsi9999 FROM contact WHERE lblVersion='13AR' AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		aspAsi9999 = rsDB("aspAsi9999")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS aspOasi9999 FROM contact WHERE lblVersion='13AO' AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		aspOasi9999 = rsDB("aspOasi9999")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS asset9999 FROM contact WHERE lblVersion='13A' AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		asset9999 = rsDB("asset9999")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS assetTask9999 FROM contact WHERE lblVersion='13TA' AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		assetTask9999 = rsDB("assetTask9999")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS assetPos9999 FROM contact WHERE lblVersion='13PA' AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		assetPos9999 = rsDB("assetPos9999")
		rsDB.Close
		asi9999_360 = getPeriodEvaluatorCount(startDate, endDate, 9998, 10000, 0, 1, groupList360)
		aspAsi9999_360 = getPeriodAspEvaluatorCount(startDate, endDate, 9998, 10000, 0, 1, groupListAsp360)
		rsDB.Open "SELECT COUNT(ID) AS total9999 FROM contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		total9999 = rsDB("total9999") + asset9999 + assetTask9999 + assetPos9999 + asi9999_360 + aspAsi9999_360
		rsDB.Close

	'	Group 1 to 9999 Composites
		rsDB.Open "SELECT COUNT(compositeID) AS rangeComAsi FROM composites WHERE groupCode > 0 AND (lblVersion='13G' OR lblVersion='13F' OR lblVersion='13M') AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", comConn,1,1
		rangeComAsi = rsDB("rangeComAsi")
		rsDB.Close
		
		rsDB.Open "SELECT COUNT(compositeID) AS rangeComOasi FROM composites WHERE groupCode > 0 AND (lblVersion='13GO' OR lblVersion='13FO' OR lblVersion='13MO') AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", comConn,1,1
		rangeComOasi = rsDB("rangeComOasi")
		rsDB.Close
		
		rangeComAsset = 0
		rangeComAsi360 = 0
		rangeCom = rangeComAsi + rangeComOasi
		
	'	DeActivated Group 1 to 9999 records
		rsDB.Open "SELECT COUNT(ID) AS rangeAsiDeActivated FROM contact WHERE lblVersion='13R' AND groupCode > 0 AND activeRecord=false AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
		rangeAsiDeActivated = rsDB("rangeAsiDeActivated")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS rangeOasiDeActivated FROM contact WHERE lblVersion='13O' AND groupCode > 0 AND activeRecord=false AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
		rangeOasiDeActivated = rsDB("rangeOasiDeActivated")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS rangeAspAsiDeActivated FROM contact WHERE lblVersion='13AR' AND groupCode > 0 AND activeRecord=false AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
		rangeAspAsiDeActivated = rsDB("rangeAspAsiDeActivated")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS rangeAspOasiDeActivated FROM contact WHERE lblVersion='13AO' AND groupCode > 0 AND activeRecord=false AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
		rangeAspOasiDeActivated = rsDB("rangeAspOasiDeActivated")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS rangeAssetDeActivated FROM contact WHERE lblVersion='13A' AND activeRecord=false AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", assetConn,1,1
		rangeAssetDeActivated = rsDB("rangeAssetDeActivated")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS rangeTaskAssetDeActivated FROM contact WHERE lblVersion='13TA' AND activeRecord=false AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", assetConn,1,1
		rangeTaskAssetDeActivated = rsDB("rangeTaskAssetDeActivated")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS rangePosAssetDeActivated FROM contact WHERE lblVersion='13PA' AND activeRecord=false AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", assetConn,1,1
		rangePosAssetDeActivated = rsDB("rangePosAssetDeActivated")
		rsDB.Close
		rangeAsiDeActivated360 = getPeriodEvaluatorCount(startDate, endDate, 0, "", 1, 0, groupList360)
		rangeAspAsiDeActivated360 = getPeriodAspEvaluatorCount(startDate, endDate, 0, "", 1, 0, groupListAsp360)
		rsDB.Open "SELECT COUNT(ID) AS rangeTotalDeActivated FROM contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND groupCode > 0 AND activeRecord=false AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
		rangeTotalDeActivated = rsDB("rangeTotalDeActivated") + rangeAssetDeActivated + rangeTaskAssetDeActivated + rangePosAssetDeActivated + rangeAsiDeActivated360 + rangeAspAsiDeActivated360
		rsDB.Close
		
	'	Updated Group 1 to 9999 records
		rsDB.Open "SELECT COUNT(ID) AS rangeAssetUpdated FROM contact WHERE lblVersion='13A' and (dateUpdated >= '" & formatDate(startDate) & "' AND dateUpdated<='" & formatDate(endDate) & "' AND dateAdded <> dateUpdated);", assetConn,1,1
		rangeAssetUpdated = rsDB("rangeAssetUpdated")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS rangeTaskAssetUpdated FROM contact WHERE lblVersion='13TA' and (dateUpdated >= '" & formatDate(startDate) & "' AND dateUpdated<='" & formatDate(endDate) & "' AND dateAdded <> dateUpdated);", assetConn,1,1
		rangeAssetTaskUpdated = rsDB("rangeTaskAssetUpdated")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS rangePosAssetUpdated FROM contact WHERE lblVersion='13PA' and (dateUpdated >= '" & formatDate(startDate) & "' AND dateUpdated<='" & formatDate(endDate) & "' AND dateAdded <> dateUpdated);", assetConn,1,1
		rangePosAssetUpdated = rsDB("rangePosAssetUpdated")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS rangeAsiOasiUpdated FROM contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND groupCode > 0 AND (dateUpdated >= '" & formatDate(startDate) & "' AND dateUpdated<='" & formatDate(endDate) & "' AND dateAdded <> dateUpdated);", instConn,1,1
		rangeAsiOasiUpdated = rsDB("rangeAsiOasiUpdated")
		rsDB.Close
		range360Updated = getPeriodEvaluatorCount(startDate, endDate, 0, "", 0, 1, groupList360)
		rangeAsp360Updated = getPeriodAspEvaluatorCount(startDate, endDate, 0, "", 0, 1, groupListAsp360)
		
	'	All Group 1 to 9999 records
		rsDB.Open "SELECT COUNT(ID) AS rangeAllAsi FROM contact WHERE groupCode > 0 AND (lblVersion='13R' OR lblVersion='13G' OR lblVersion='13F' OR lblVersion='13M') AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		rangeAllAsi = rsDB("rangeAllAsi")
		rsDB.Close
		
		rsDB.Open "SELECT COUNT(ID) AS rangeAllOasi FROM contact WHERE groupCode > 0 AND (lblVersion='13O' OR lblVersion='13GO' OR lblVersion='13FO' OR lblVersion='13MO') AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		rangeAllOasi = rsDB("rangeAllOasi")
		rsDB.Close
		
		rsDB.Open "SELECT COUNT(ID) AS rangeAllAspAsi FROM contact WHERE groupCode > 0 AND (lblVersion='13AR' OR lblVersion='13AG' OR lblVersion='13AF' OR lblVersion='13AM') AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		rangeAllAspAsi = rsDB("rangeAllAspAsi")
		rsDB.Close
		
		rsDB.Open "SELECT COUNT(ID) AS rangeAllAspOasi FROM contact WHERE groupCode > 0 AND (lblVersion='13AO' OR lblVersion='13AGO' OR lblVersion='13AFO' OR lblVersion='13AMO') AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		rangeAllAspOasi = rsDB("rangeAllAspOasi")
		rsDB.Close
		
		rsDB.Open "SELECT COUNT(ID) AS rangeAllAsset FROM contact WHERE groupCode > 0 AND lblVersion='13A' AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		rangeAllAsset = rsDB("rangeAllAsset")
		rsDB.Close
		
		rsDB.Open "SELECT COUNT(ID) AS rangeAllTaskAsset FROM contact WHERE groupCode > 0 AND lblVersion='13TA' AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		rangeAllTaskAsset = rsDB("rangeAllTaskAsset")
		rsDB.Close
		
		rsDB.Open "SELECT COUNT(ID) AS rangeAllPosAsset FROM contact WHERE groupCode > 0 AND lblVersion='13PA' AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		rangeAllPosAsset = rsDB("rangeAllPosAsset")
		rsDB.Close
		
		rangeAllAsi360 = getPeriodEvaluatorCount(startDate, endDate, 0, "", 0, 1, groupList360)
		rangeAllAspAsi360 = getPeriodAspEvaluatorCount(startDate, endDate, 0, "", 0, 1, groupListAsp360)
		rangeAllTotal = rangeAllAsi + rangeAllOasi + rangeAllAspAsi + rangeAllAspOasi + rangeAllAsset + rangeAllTaskAsset + rangeAllPosAsset + rangeAllAsi360 + rangeAllAspAsi360
		
		rangeGroupCodeTotal = 0

	'	+++++++++++++++++++++++++++++++++++++++++++++++++++
	'	+++++	1/1/1980 till end of range
	'	Group 1 to 9999 inventories (All)
		rsDB.Open "SELECT COUNT(ID) AS totalAsi FROM contact WHERE (lblVersion='13R') AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		totalAsi = rsDB("totalAsi")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS totalOasi FROM contact WHERE (lblVersion='13O') AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		totalOasi = rsDB("totalOasi")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS totalAspAsi FROM contact WHERE (lblVersion='13AR') AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		totalAspAsi = rsDB("totalAspAsi")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS totalAspOasi FROM contact WHERE (lblVersion='13AO') AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		totalAspOasi = rsDB("totalAspOasi")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS totalAsset FROM contact WHERE lblVersion='13A' AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		totalAsset = rsDB("totalAsset")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS totalTaskAsset FROM contact WHERE lblVersion='13TA' AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		totalTaskAsset = rsDB("totalTaskAsset")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS totalPosAsset FROM contact WHERE lblVersion='13PA' AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		totalPosAsset = rsDB("totalPosAsset")
		rsDB.Close
		totalAsi360 = getPeriodEvaluatorCount("", endDate, 0, "", 0, 1, groupList360)
		totalAspAsi360 = getPeriodAspEvaluatorCount("", endDate, 0, "", 0, 1, groupListAsp360)
		rsDB.Open "SELECT COUNT(ID) AS totalTotal FROM contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		totalTotal = rsDB("totalTotal") + totalAsset + totalTaskAsset + totalPosAsset + totalAsi360 + totalAspAsi360
		rsDB.Close
			
	'	Group 1 to 9999 Composites
		rsDB.Open "SELECT COUNT(ID) AS totalComAsi FROM contact WHERE groupCode > 0 AND (lblVersion='13G' OR lblVersion='13F' OR lblVersion='13M') AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		totalComAsi = rsDB("totalComAsi")
		rsDB.Close
		
		rsDB.Open "SELECT COUNT(ID) AS totalComOasi FROM contact WHERE groupCode > 0 AND (lblVersion='13GO' OR lblVersion='13FO' OR lblVersion='13MO') AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		totalComOasi = rsDB("totalComOasi")
		rsDB.Close
		
		totalComAsset = 0
		totalComAsi360 = 0
		totalCom = totalComAsi + totalComOasi
		
	'	DeActivated Group 1 to 9999 records
		rsDB.Open "SELECT COUNT(ID) AS totalAsiDeActivated FROM contact WHERE lblVersion='13R' AND groupCode > 0 AND activeRecord=false AND (dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
		totalAsiDeActivated = rsDB("totalAsiDeActivated")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS totalOasiDeActivated FROM contact WHERE lblVersion='13O' AND groupCode > 0 AND activeRecord=false AND (dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
		totalOasiDeActivated = rsDB("totalOasiDeActivated")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS totalAspAsiDeActivated FROM contact WHERE lblVersion='13AR' AND groupCode > 0 AND activeRecord=false AND (dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
		totalAspAsiDeActivated = rsDB("totalAspAsiDeActivated")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS totalAspOasiDeActivated FROM contact WHERE lblVersion='13AO' AND groupCode > 0 AND activeRecord=false AND (dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
		totalAspOasiDeActivated = rsDB("totalAspOasiDeActivated")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS totalAssetDeActivated FROM contact WHERE lblVersion='13A' AND activeRecord=false AND (dateDeleted<='" & formatDate(endDate) & "');", assetConn,1,1
		totalAssetDeActivated = rsDB("totalAssetDeActivated")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS totalTaskAssetDeActivated FROM contact WHERE lblVersion='13TA' AND activeRecord=false AND (dateDeleted<='" & formatDate(endDate) & "');", assetConn,1,1
		totalTaskAssetDeActivated = rsDB("totalTaskAssetDeActivated")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS totalPosAssetDeActivated FROM contact WHERE lblVersion='13PA' AND activeRecord=false AND (dateDeleted<='" & formatDate(endDate) & "');", assetConn,1,1
		totalPosAssetDeActivated = rsDB("totalPosAssetDeActivated")
		rsDB.Close
		totalAsiDeActivated360 = getPeriodEvaluatorCount("", endDate, 0, "", 1, 0, groupList360)
		totalAspAsiDeActivated360 = getPeriodAspEvaluatorCount("", endDate, 0, "", 1, 0, groupListAsp360)
		rsDB.Open "SELECT COUNT(ID) AS totalTotalDeActivated FROM contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND groupCode > 0 AND activeRecord=false AND (dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
		totalTotalDeActivated = rsDB("totalTotalDeActivated") + totalAssetDeActivated + totalTaskAssetDeActivated + totalPosAssetDeActivated + totalAsiDeActivated360 + totalAspAsiDeActivated360
		rsDB.Close

	'	All Group 1 to 9999 records
		rsDB.Open "SELECT COUNT(ID) AS totalRecordsAsi FROM contact WHERE groupCode > 0 AND (lblVersion='13R' OR lblVersion='13G' OR lblVersion='13F' OR lblVersion='13M') AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		totalRecordsAsi = rsDB("totalRecordsAsi")
		rsDB.Close
		
		rsDB.Open "SELECT COUNT(ID) AS totalRecordsOasi FROM contact WHERE groupCode > 0 AND (lblVersion='13O' OR lblVersion='13GO' OR lblVersion='13FO' OR lblVersion='13MO') AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		totalRecordsOasi = rsDB("totalRecordsOasi")
		rsDB.Close
		
		rsDB.Open "SELECT COUNT(ID) AS totalRecordsAspAsi FROM contact WHERE groupCode > 0 AND (lblVersion='13AR' OR lblVersion='13AG' OR lblVersion='13AF' OR lblVersion='13AM') AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		totalRecordsAspAsi = rsDB("totalRecordsAspAsi")
		rsDB.Close
		
		rsDB.Open "SELECT COUNT(ID) AS totalRecordsAspOasi FROM contact WHERE groupCode > 0 AND (lblVersion='13AO' OR lblVersion='13AGO' OR lblVersion='13AFO' OR lblVersion='13AMO') AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
		totalRecordsAspOasi = rsDB("totalRecordsAspOasi")
		rsDB.Close
		
		rsDB.Open "SELECT COUNT(ID) AS totalRecordsAsset FROM contact WHERE groupCode > 0 AND lblVersion='13A' AND (dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		totalRecordsAsset = rsDB("totalRecordsAsset")
		rsDB.Close
		
		rsDB.Open "SELECT COUNT(ID) AS totalRecordsTaskAsset FROM contact WHERE groupCode > 0 AND lblVersion='13TA' AND (dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		totalRecordsTaskAsset = rsDB("totalRecordsTaskAsset")
		rsDB.Close
		
		rsDB.Open "SELECT COUNT(ID) AS totalRecordsPosAsset FROM contact WHERE groupCode > 0 AND lblVersion='13PA' AND (dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
		totalRecordsPosAsset = rsDB("totalRecordsPosAsset")
		rsDB.Close
		
		totalRecordsAsi360 = getPeriodEvaluatorCount("", endDate, 0, "", 0, 1, groupList360)
		
		totalRecordsAspAsi360 = getPeriodAspEvaluatorCount("", endDate, 0, "", 0, 1, groupListAsp360)
		
		totalRecordsTotal = totalRecordsAsi + totalRecordsOasi + totalRecordsAspAsi + totalRecordsAspOasi + totalRecordsAsset + totalRecordsTaskAsset + totalRecordsPosAsset + totalRecordsAsi360 + totalRecordsAspAsi360

	'	All Records in the log.mdb info table
		rsDB.Open "SELECT COUNT(ID) AS infoTableCount FROM info WHERE logID > 0;", logConn,1,1
		infoTableCount = rsDB("infoTableCount")
		rsDB.Close
		rsDB.Open "SELECT COUNT(ID) AS newInfoTableCount FROM info WHERE logID > 0 AND ((dateAdded>'" & formatDate(endDate) & "' AND activeRecord=true) OR (dateDeleted>'" & formatDate(endDate) & "' AND activeRecord=false));", logConn,1,1
		newInfoTableCount = rsDB("newInfoTableCount")
		rsDB.Close
		totalGroupCodeTotal = infoTableCount - newInfoTableCount
		
	'	added/deleted records in the log.mdb info table
		'jw rsDB.Open "SELECT DISTINCT COUNT(ID) AS rangeLogTotal FROM info WHERE logID > 0 AND ((dateAdded>=#" & startDate & "# AND dateAdded<=#" & endDate & "# AND activeRecord=true) OR (dateDeleted>=#" & startDate & "# AND dateDeleted<=#" & endDate & "# AND activeRecord=false));", logConn,1,1
		rsDB.Open "SELECT DISTINCT COUNT(ID) AS rangeLogTotal FROM info WHERE logID > 0 AND ((dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "' AND activeRecord=true) OR (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "' AND dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "' AND activeRecord=false));", logConn,1,1
		rangeLogTotal = rsDB("rangeLogTotal")
		rsDB.Close

		rangeAsiTotal = asiUser+asi9000+asi9999-rangeAsiDeActivated
		rangeOasiTotal = oasiUser+oasi9000+oasi9999-rangeOasiDeActivated
		rangeAspAsiTotal = aspAsiUser+aspAsi9000+aspAsi9999-rangeAspAsiDeActivated
		rangeAspOasiTotal = aspOasiUser+aspOasi9000+aspOasi9999-rangeAspOasiDeActivated
		rangeAssetTotal = assetUser+asset9000+asset9999-rangeAssetDeActivated
		rangeTaskAssetTotal = assetTaskUser+assetTask9000+assetTask9999-rangeTaskAssetDeActivated
		rangePosAssetTotal = assetPosUser+assetPos9000+assetPos9999-rangePosAssetDeActivated
		rangeAsiTotal360 = asiUser360+asi9000_360+asi9999_360-rangeAsiDeActivated360
		rangeAspAsiTotal360 = aspAsiUser360+aspAsi9000_360+aspAsi9999_360-rangeAspAsiDeActivated360
		rangeTotalTotal = totalUser+total9000+total9999-rangeTotalDeActivated
			
		totalAsiTotal = totalAsi+totalComAsi-totalAsiDeActivated
		totalOasiTotal = totalOasi+totalComOasi-totalOasiDeActivated
		totalAspAsiTotal = totalAspAsi+totalComAsi-totalAspAsiDeActivated
		totalAspOasiTotal = totalAspOasi+totalComOasi-totalAspOasiDeActivated
		totalAssetTotal = totalAsset+totalComAsset-totalAssetDeActivated
		totalTaskAssetTotal = totalTaskAsset+totalComTaskAsset-totalTaskAssetDeActivated
		totalPosAssetTotal = totalPosAsset+totalComPosAsset-totalPosAssetDeActivated
		totalAsiTotal360 = totalAsi360+totalComAsi360-totalAsiDeActivated360
		totalAspAsiTotal360 = totalAspAsi360+totalComAspAsi360-totalAspAsiDeActivated360
		totalTotalTotal = totalTotal+totalCom-totalTotalDeActivated

		if autoCreate and urlWeek = "last" then ' do scheduled task 
	'		update instruments.txt log file
			set fs = CreateObject("Scripting.FileSystemObject")
			
			logDate = "1/1/1980"
			if fs.fileExists(serverLogFileName) then ' get last entry - verify no duplicate will be made
			
				set f = fs.OpenTextFile( serverLogFileName , 1 )' ForReading = 1, ForWriting = 2, ForAppending = 8
				do while not f.atEndOfStream ' get last line in file
					lastLine = f.readLine
				loop
				set f = nothing
			
				if inStr(lastLine,",") > 1 then 
					logDate = left(lastLine,inStr(lastLine,",")-1)
					if not isDate(logDate) then logDate = "1/1/1980"
				end if
				
				if cDate(logDate) <> endDate then ' add info to log
					set f = fs.OpenTextFile( serverLogFileName , 8 ,true )' ForReading = 1, ForWriting = 2, ForAppending = 8
					f.writeline(endDate & "," & totalAsiTotal & "," & totalOasiTotal & "," & totalAspAsiTotal & "," & totalAspOasiTotal & "," & totalAssetTotal & "," & totalTaskAssetTotal & "," & totalPosAssetTotal & "," & totalAsiTotal360 & "," & totalAspAsiTotal360 & "," & totalTotalTotal & "," & totalGroupCodeTotal)
					
					Response.Write("<br>" & endDate & "," & totalAsiTotal & "," & totalOasiTotal & "," & totalAspAsiTotal & "," & totalAspOasiTotal & "," & totalAssetTotal & "," & totalTaskAssetTotal & "," & totalPosAssetTotal & "," & totalAsiTotal360 & "," & totalAspAsiTotal360 & "," & totalTotalTotal & "," & totalGroupCodeTotal)
				end if ' cDate(logDate) <> endDate
				
				set f = nothing
				set fs = nothing
			else ' no log file found
				response.write "<br><font color='#990000'>The Log file could not be found:</font> " & serverLogFileName
				exit do

			end if ' fs.fileExists(serverLogFileName)
		else
			response.write "<br>Nothing to do"
			exit do
		end if

	loop until cDate(endDate) >= actEndDate

	set fs = nothing
	set rsDB = nothing
%>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>