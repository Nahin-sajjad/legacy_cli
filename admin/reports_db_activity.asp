<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com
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
	'dim jwEmail
	'jwEmail="jw4results@gmail.com"

	dim emailSend
	emailSend = Request.QueryString("emailSend")

'	functions in this page:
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
	frameName = "reports_db_activity_dev"
	tableWidth = 900
	colSpan = 3
	
	emailTableWidth = 900
	emailColSpan = 12

	pageTitle = "Database Activity"
	basePageTitle = "<a href='https://assess.connectiveleadership.com/admin/reports.asp' class='linkHeading'>Reports:</a>&nbsp;"

	serverLogFileName = server.MapPath("/results/dblog/instruments.txt")

'	+++++	Set default date range variables
'	Find current week (Sunday - Saturday) as default
	startDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+1)
	endDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+7)
'	response.write "<br>endDate=" & endDate & ", year=" & year(date()) & ", month=" & month(date()) & ", day=" & day(date()) & ", weekday=" & weekday(date()) 'jwtest
	
	urlWeek = Request.QueryString("week")
	if urlWeek = "last" then
		startDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+1-7) ' (Sunday - Saturday) as default
		endDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+7-7)
		pageTitle = "Week " & datePart("ww",endDate) & " Database Activity (Week ending " & endDate & ")"
	end if	
	
	urlMonth = Request.QueryString("month")
	urlYear = Request.QueryString("year")
	if urlMonth <> "" then
		theMonth = Request.QueryString("month")
		if theMonth = "last" then
			startDate = dateSerial(year(date()),month(date())-1,1)
			endDate = dateSerial(year(date()),month(date()),0)
			else
				if not isNumeric(theMonth) or theMonth = "" then theMonth = month(date())
		
				startDate = dateSerial(year(date()),theMonth,1)
				endDate = dateSerial(year(date()),theMonth+1,0)
				if urlYear = "last" then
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
	defaultSingleEmailSubject = "ASI database activity summary"' & application("domainName")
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
		
		singleEmail = checkNull(Request.Form("singleEmail"),"memo")
		singleEmailSubject = checkNull(Request.Form("singleEmailSubject"),"memo")
		singleEmailBody = checkNull(Request.Form("singleEmailBody"),"memo")
		if isNull(singleEmailSubject) or singleEmailSubject = "" then singleEmailSubject = defaultSingleEmailSubject
		
		emailReport = checkNull(Request.Form("emailReport"),"t/f") ' functions_formatting

'		+++++	Re-configure date range if new range entered
		startDate = dateSerial(startYear,startMonth,startDay)
		endDate = dateSerial(endYear,endMonth,endDay)
		urlWeek = ""
		urlMonth = ""
		urlYear = ""
'		Response.Write("<br>startYear=" & startYear & " : startMonth=" & startMonth & " : monthsToUse=" & monthsToUse)
'		Response.Write("<br>startDate=" & startDate & " : endDate=" & endDate )

	end if ' newDates or emailReport

	set rsDB = Server.CreateObject("ADODB.Recordset")

	set rsDBfunction2 = Server.CreateObject("ADODB.Recordset")
	subSQL = "SELECT info.groupCode FROM log.info WHERE groupTypeID=2 GROUP BY groupCode" 'get all groups that are 360's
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
	subSQL = "SELECT contact.groupCode FROM instruments.contact INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE (lblVersion='13EM' OR lblVersion='13EF') group by groupCode"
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

'	+++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	Date range used
'	Group 1 to 9999 inventories
	rsDB.Open "SELECT COUNT(ID) AS rangeAsi FROM instruments.contact WHERE (lblVersion='13R') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	rangeAsi = CLng(rsDB("rangeAsi"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeOasi FROM instruments.contact WHERE (lblVersion='13O') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	rangeOasi = CLng(rsDB("rangeOasi"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeAspAsi FROM instruments.contact WHERE (lblVersion='13AR') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	rangeAspAsi = CLng(rsDB("rangeAspAsi"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeAspOasi FROM instruments.contact WHERE (lblVersion='13AO') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	rangeAspOasi = CLng(rsDB("rangeAspOasi"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeAsset FROM asset.contact WHERE (lblVersion='13A') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	rangeAsset = CLng(rsDB("rangeAsset"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeTaskAsset FROM asset.contact WHERE (lblVersion='13TA') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	rangeTaskAsset = CLng(rsDB("rangeTaskAsset"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangePosAsset FROM asset.contact WHERE (lblVersion='13PA') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	rangePosAsset = CLng(rsDB("rangePosAsset"))
	rsDB.Close
	rangeAsi360 = getPeriodEvaluatorCount(startDate, endDate, 0, "", 0, 1, groupList360)
	rangeAspAsi360 = getPeriodAspEvaluatorCount(startDate, endDate, 0, "", 0, 1, groupListAsp360)
	rsDB.Open "SELECT COUNT(ID) AS rangeTotal FROM instruments.contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND groupCode > 0 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	rangeTotal = CLng(rsDB("rangeTotal")) + CLng(rangeAsset) + CLng(rangeTaskAsset) + CLng(rangePosAsset) + CLng(rangeAsi360) + CLng(rangeAspAsi360)
	rsDB.Close
	
'	Group 1 to 8999 inventories (Do for details and double check)
	newstartDate = (DateAdd("d",-1,startDate))
	rsDB.Open "SELECT COUNT(ID) AS asiUser FROM instruments.contact WHERE lblVersion='13R' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(newstartDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	asiUser = CLng(rsDB("asiUser"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS oasiUser FROM instruments.contact WHERE lblVersion='13O' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(newstartDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	oasiUser = CLng(rsDB("oasiUser"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS aspAsiUser FROM instruments.contact WHERE lblVersion='13AR' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(newstartDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	aspAsiUser = CLng(rsDB("aspAsiUser"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS aspOasiUser FROM instruments.contact WHERE lblVersion='13AO' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(newstartDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	aspOasiUser = CLng(rsDB("aspOasiUser"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetUser FROM asset.contact WHERE lblVersion='13A' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(newstartDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	assetUser = CLng(rsDB("assetUser"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetTaskUser FROM asset.contact WHERE lblVersion='13TA' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(newstartDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	assetTaskUser = CLng(rsDB("assetTaskUser"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetPosUser FROM asset.contact WHERE lblVersion='13PA' AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(newstartDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	assetPosUser = CLng(rsDB("assetPosUser"))
	rsDB.Close
	asiUser360 = getPeriodEvaluatorCount(startDate, endDate, 0, 9000, 0, 1, groupList360)
	aspAsiUser360 = getPeriodAspEvaluatorCount(startDate, endDate, 0, 9000, 0, 1, groupListAsp360)
	rsDB.Open "SELECT COUNT(ID) AS totalUser FROM instruments.contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND ( groupCode > 0 AND groupCode < 9000) AND (dateAdded>='" & formatDate(newstartDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	totalUser = CLng(rsDB("totalUser")) + CLng(assetUser) + CLng(assetTaskUser) + CLng(assetPosUser) + CLng(asiUser360) + CLng(aspAsiUser360)
	rsDB.Close
	
'	Group 9000 to 9998 inventories - Administrative series
	rsDB.Open "SELECT COUNT(ID) AS asi9000 FROM instruments.contact WHERE lblVersion='13R' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	asi9000 = CLng(rsDB("asi9000"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS oasi9000 FROM instruments.contact WHERE lblVersion='13O' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	oasi9000 = CLng(rsDB("oasi9000"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS aspAsi9000 FROM instruments.contact WHERE lblVersion='13AR' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	aspAsi9000 = CLng(rsDB("aspAsi9000"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS aspOasi9000 FROM instruments.contact WHERE lblVersion='13AO' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	aspOasi9000 = CLng(rsDB("aspOasi9000"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS asset9000 FROM asset.contact WHERE lblVersion='13A' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	asset9000 = CLng(rsDB("asset9000"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetTask9000 FROM asset.contact WHERE lblVersion='13TA' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	assetTask9000 = CLng(rsDB("assetTask9000"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetPos9000 FROM asset.contact WHERE lblVersion='13PA' AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	assetPos9000 = CLng(rsDB("assetPos9000"))
	rsDB.Close
	asi9000_360 = getPeriodEvaluatorCount(startDate, endDate, 8999, 9999, 0, 1, groupList360)
	aspAsi9000_360 = getPeriodAspEvaluatorCount(startDate, endDate, 8999, 9999, 0, 1, groupListAsp360)
	rsDB.Open "SELECT COUNT(ID) AS total9000 FROM instruments.contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND ( groupCode >= 9000 AND groupCode < 9999) AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	total9000 = CLng(rsDB("total9000")) + CLng(asset9000) + CLng(assetTask9000) + CLng(assetPos9000) + CLng(asi9000_360) + CLng(aspAsi9000_360)
	rsDB.Close
		
'	Group 9999 inventories
	rsDB.Open "SELECT COUNT(ID) AS asi9999 FROM instruments.contact WHERE lblVersion='13R' AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	asi9999 = CLng(rsDB("asi9999"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS oasi9999 FROM instruments.contact WHERE lblVersion='13O' AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	oasi9999 = CLng(rsDB("oasi9999"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS aspAsi9999 FROM instruments.contact WHERE lblVersion='13AR' AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	aspAsi9999 = CLng(rsDB("aspAsi9999"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS aspOasi9999 FROM instruments.contact WHERE lblVersion='13AO' AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	aspOasi9999 = CLng(rsDB("aspOasi9999"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS asset9999 FROM asset.contact WHERE lblVersion='13A' AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	asset9999 = CLng(rsDB("asset9999"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetTask9999 FROM asset.contact WHERE lblVersion='13TA' AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	assetTask9999 = CLng(rsDB("assetTask9999"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetPos9999 FROM asset.contact WHERE lblVersion='13PA' AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	assetPos9999 = CLng(rsDB("assetPos9999"))
	rsDB.Close
	asi9999_360 = getPeriodEvaluatorCount(startDate, endDate, 9998, 10000, 0, 1, groupList360)
	aspAsi9999_360 = getPeriodAspEvaluatorCount(startDate, endDate, 9998, 10000, 0, 1, groupListAsp360)
	rsDB.Open "SELECT COUNT(ID) AS total9999 FROM instruments.contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND groupCode = 9999 AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	total9999 = CLng(rsDB("total9999")) + CLng(asset9999) + CLng(assetTask9999) + CLng(assetPos9999) + CLng(asi9999_360) + CLng(aspAsi9999_360)
	rsDB.Close

'	Group 1 to 9999 Composites
	rsDB.Open "SELECT COUNT(compositeID) AS rangeComAsi FROM composites.composites WHERE groupCode > 0 AND (lblVersion='13G' OR lblVersion='13F' OR lblVersion='13M') AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", comConn,1,1
	rangeComAsi = CLng(rsDB("rangeComAsi"))
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(compositeID) AS rangeComOasi FROM composites.composites WHERE groupCode > 0 AND (lblVersion='13GO' OR lblVersion='13FO' OR lblVersion='13MO') AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", comConn,1,1
	rangeComOasi = CLng(rsDB("rangeComOasi"))
	rsDB.Close
	
	rangeComAsset = 0
	rangeComAsi360 = 0
	rangeCom = CLng(rangeComAsi) + CLng(rangeComOasi)
	
'	DeActivated Group 1 to 9999 records
	rsDB.Open "SELECT COUNT(ID) AS rangeAsiDeActivated FROM instruments.contact WHERE lblVersion='13R' AND groupCode > 0 AND activeRecord=0 AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
	rangeAsiDeActivated = CLng(rsDB("rangeAsiDeActivated"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeOasiDeActivated FROM instruments.contact WHERE lblVersion='13O' AND groupCode > 0 AND activeRecord=0 AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
	rangeOasiDeActivated = CLng(rsDB("rangeOasiDeActivated"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeAspAsiDeActivated FROM instruments.contact WHERE lblVersion='13AR' AND groupCode > 0 AND activeRecord=0 AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
	rangeAspAsiDeActivated = CLng(rsDB("rangeAspAsiDeActivated"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeAspOasiDeActivated FROM instruments.contact WHERE lblVersion='13AO' AND groupCode > 0 AND activeRecord=0 AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
	rangeAspOasiDeActivated = CLng(rsDB("rangeAspOasiDeActivated"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeAssetDeActivated FROM asset.contact WHERE lblVersion='13A' AND activeRecord=0 AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", assetConn,1,1
	rangeAssetDeActivated = CLng(rsDB("rangeAssetDeActivated"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeTaskAssetDeActivated FROM asset.contact WHERE lblVersion='13TA' AND activeRecord=0 AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", assetConn,1,1
	rangeTaskAssetDeActivated = CLng(rsDB("rangeTaskAssetDeActivated"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangePosAssetDeActivated FROM asset.contact WHERE lblVersion='13PA' AND activeRecord=0 AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", assetConn,1,1
	rangePosAssetDeActivated = CLng(rsDB("rangePosAssetDeActivated"))
	rsDB.Close
	rangeAsiDeActivated360 = getPeriodEvaluatorCount(startDate, endDate, 0, "", 1, 0, groupList360)
	rangeAspAsiDeActivated360 = getPeriodAspEvaluatorCount(startDate, endDate, 0, "", 1, 0, groupListAsp360)
	rsDB.Open "SELECT COUNT(ID) AS rangeTotalDeActivated FROM instruments.contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND groupCode > 0 AND activeRecord=0 AND (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
	rangeTotalDeActivated = CLng(rsDB("rangeTotalDeActivated")) + CLng(rangeAssetDeActivated) + CLng(rangeTaskAssetDeActivated) + CLng(rangePosAssetDeActivated) + CLng(rangeAsiDeActivated360) + CLng(rangeAspAsiDeActivated360)
	rsDB.Close
	
'	Updated Group 1 to 9999 records
	rsDB.Open "SELECT COUNT(ID) AS rangeAssetUpdated FROM asset.contact WHERE lblVersion='13A' and (dateUpdated >= '" & formatDate(startDate) & "' AND dateUpdated<='" & formatDate(endDate) & "' AND dateAdded <> dateUpdated);", assetConn,1,1
	rangeAssetUpdated = CLng(rsDB("rangeAssetUpdated"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeTaskAssetUpdated FROM asset.contact WHERE lblVersion='13TA' and (dateUpdated >= '" & formatDate(startDate) & "' AND dateUpdated<='" & formatDate(endDate) & "' AND dateAdded <> dateUpdated);", assetConn,1,1
	rangeAssetTaskUpdated = CLng(rsDB("rangeTaskAssetUpdated"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangePosAssetUpdated FROM asset.contact WHERE lblVersion='13PA' and (dateUpdated >= '" & formatDate(startDate) & "' AND dateUpdated<='" & formatDate(endDate) & "' AND dateAdded <> dateUpdated);", assetConn,1,1
	rangePosAssetUpdated = CLng(rsDB("rangePosAssetUpdated"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS rangeAsiOasiUpdated FROM instruments.contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND groupCode > 0 AND (dateUpdated >= '" & formatDate(startDate) & "' AND dateUpdated<='" & formatDate(endDate) & "' AND dateAdded <> dateUpdated);", instConn,1,1
	rangeAsiOasiUpdated = CLng(rsDB("rangeAsiOasiUpdated"))
	rsDB.Close
	range360Updated = getPeriodEvaluatorCount(startDate, endDate, 0, "", 0, 1, groupList360)
	rangeAsp360Updated = getPeriodAspEvaluatorCount(startDate, endDate, 0, "", 0, 1, groupListAsp360)
	
'	All Group 1 to 9999 records
	rsDB.Open "SELECT COUNT(ID) AS rangeAllAsi FROM instruments.contact WHERE groupCode > 0 AND (lblVersion='13R' OR lblVersion='13G' OR lblVersion='13F' OR lblVersion='13M') AND (dateAdded>='" & formatDate(newstartDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	rangeAllAsi = CLng(rsDB("rangeAllAsi"))
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS rangeAllOasi FROM instruments.contact WHERE groupCode > 0 AND (lblVersion='13O' OR lblVersion='13GO' OR lblVersion='13FO' OR lblVersion='13MO') AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	rangeAllOasi = CLng(rsDB("rangeAllOasi"))
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS rangeAllAspAsi FROM instruments.contact WHERE groupCode > 0 AND (lblVersion='13AR' OR lblVersion='13AG' OR lblVersion='13AF' OR lblVersion='13AM') AND (dateAdded>='" & formatDate(newstartDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	rangeAllAspAsi = CLng(rsDB("rangeAllAspAsi"))
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS rangeAllAspOasi FROM instruments.contact WHERE groupCode > 0 AND (lblVersion='13AO' OR lblVersion='13AGO' OR lblVersion='13AFO' OR lblVersion='13AMO') AND (dateAdded>='" & formatDate(newstartDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	rangeAllAspOasi = CLng(rsDB("rangeAllAspOasi"))
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS rangeAllAsset FROM asset.contact WHERE groupCode > 0 AND lblVersion='13A' AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	rangeAllAsset = CLng(rsDB("rangeAllAsset"))
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS rangeAllTaskAsset FROM asset.contact WHERE groupCode > 0 AND lblVersion='13TA' AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	rangeAllTaskAsset = CLng(rsDB("rangeAllTaskAsset"))
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS rangeAllPosAsset FROM asset.contact WHERE groupCode > 0 AND lblVersion='13PA' AND (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	rangeAllPosAsset = CLng(rsDB("rangeAllPosAsset"))
	rsDB.Close
	
	rangeAllAsi360 = getPeriodEvaluatorCount(startDate, endDate, 0, "", 0, 1, groupList360)
	rangeAllAspAsi360 = getPeriodAspEvaluatorCount(startDate, endDate, 0, "", 0, 1, groupListAsp360)
	rangeAllTotal = CLng(rangeAllAsi) + CLng(rangeAllOasi) + CLng(rangeAllAspAsi) + CLng(rangeAllAspOasi) + CLng(rangeAllAsset) + CLng(rangeAllTaskAsset) + CLng(rangeAllPosAsset) + CLng(rangeAllAsi360) + CLng(rangeAllAspAsi360)
	
	rangeGroupCodeTotal = 0

'	+++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	1/1/1980 till end of range
'	Group 1 to 9999 inventories (All)
	rsDB.Open "SELECT COUNT(ID) AS totalAsi FROM instruments.contact WHERE (lblVersion='13R') AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	totalAsi = CLng(rsDB("totalAsi"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalOasi FROM instruments.contact WHERE (lblVersion='13O') AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	totalOasi = CLng(rsDB("totalOasi"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAspAsi FROM instruments.contact WHERE (lblVersion='13AR') AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	totalAspAsi = CLng(rsDB("totalAspAsi"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAspOasi FROM instruments.contact WHERE (lblVersion='13AO') AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	totalAspOasi = CLng(rsDB("totalAspOasi"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAsset FROM asset.contact WHERE lblVersion='13A' AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	totalAsset = CLng(rsDB("totalAsset"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalTaskAsset FROM asset.contact WHERE lblVersion='13TA' AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	totalTaskAsset = CLng(rsDB("totalTaskAsset"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalPosAsset FROM asset.contact WHERE lblVersion='13PA' AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	totalPosAsset = CLng(rsDB("totalPosAsset"))
	rsDB.Close
	totalAsi360 = getPeriodEvaluatorCount("", endDate, 0, "", 0, 1, groupList360)
	totalAspAsi360 = getPeriodAspEvaluatorCount("", endDate, 0, "", 0, 1, groupListAsp360)
	rsDB.Open "SELECT COUNT(ID) AS totalTotal FROM instruments.contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND groupCode > 0 AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	totalTotal = CLng(rsDB("totalTotal")) + CLng(totalAsset) + CLng(totalTaskAsset) + CLng(totalPosAsset) + CLng(totalAsi360) + CLng(totalAspAsi360)
	rsDB.Close
		
'	Group 1 to 9999 Composites
	rsDB.Open "SELECT COUNT(ID) AS totalComAsi FROM instruments.contact WHERE groupCode > 0 AND (lblVersion='13G' OR lblVersion='13F' OR lblVersion='13M') AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	totalComAsi = CLng(rsDB("totalComAsi"))
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS totalComOasi FROM instruments.contact WHERE groupCode > 0 AND (lblVersion='13GO' OR lblVersion='13FO' OR lblVersion='13MO') AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	totalComOasi = CLng(rsDB("totalComOasi"))
	rsDB.Close
	
	totalCom = CLng(totalComAsi) + CLng(totalComOasi)
	
'	DeActivated Group 1 to 9999 records
	rsDB.Open "SELECT COUNT(ID) AS totalAsiDeActivated FROM instruments.contact WHERE lblVersion='13R' AND groupCode > 0 AND activeRecord=0 AND (dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
	totalAsiDeActivated = CLng(rsDB("totalAsiDeActivated"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalOasiDeActivated FROM instruments.contact WHERE lblVersion='13O' AND groupCode > 0 AND activeRecord=0 AND (dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
	totalOasiDeActivated = CLng(rsDB("totalOasiDeActivated"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAspAsiDeActivated FROM instruments.contact WHERE lblVersion='13AR' AND groupCode > 0 AND activeRecord=0 AND (dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
	totalAspAsiDeActivated = CLng(rsDB("totalAspAsiDeActivated"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAspOasiDeActivated FROM instruments.contact WHERE lblVersion='13AO' AND groupCode > 0 AND activeRecord=0 AND (dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
	totalAspOasiDeActivated = CLng(rsDB("totalAspOasiDeActivated"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAssetDeActivated FROM asset.contact WHERE lblVersion='13A' AND activeRecord=0 AND (dateDeleted<='" & formatDate(endDate) & "');", assetConn,1,1
	totalAssetDeActivated = CLng(rsDB("totalAssetDeActivated"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalTaskAssetDeActivated FROM asset.contact WHERE lblVersion='13TA' AND activeRecord=0 AND (dateDeleted<='" & formatDate(endDate) & "');", assetConn,1,1
	totalTaskAssetDeActivated = CLng(rsDB("totalTaskAssetDeActivated"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalPosAssetDeActivated FROM asset.contact WHERE lblVersion='13PA' AND activeRecord=0 AND (dateDeleted<='" & formatDate(endDate) & "');", assetConn,1,1
	totalPosAssetDeActivated = CLng(rsDB("totalPosAssetDeActivated"))
	rsDB.Close
	totalAsiDeActivated360 = getPeriodEvaluatorCount("", endDate, 0, "", 1, 0, groupList360)
	totalAspAsiDeActivated360 = getPeriodAspEvaluatorCount("", endDate, 0, "", 1, 0, groupListAsp360)
	rsDB.Open "SELECT COUNT(ID) AS totalTotalDeActivated FROM instruments.contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO') AND groupCode > 0 AND activeRecord=0 AND (dateDeleted<='" & formatDate(endDate) & "');", instConn,1,1
	totalTotalDeActivated = CLng(rsDB("totalTotalDeActivated")) + CLng(totalAssetDeActivated) + CLng(totalTaskAssetDeActivated) + CLng(totalPosAssetDeActivated) + CLng(totalAsiDeActivated360) + CLng(totalAspAsiDeActivated360)
	rsDB.Close

'	All Group 1 to 9999 records
	rsDB.Open "SELECT COUNT(ID) AS totalRecordsAsi FROM instruments.contact WHERE groupCode > 0 AND (lblVersion='13R' OR lblVersion='13G' OR lblVersion='13F' OR lblVersion='13M') AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	totalRecordsAsi = CLng(rsDB("totalRecordsAsi"))
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS totalRecordsOasi FROM instruments.contact WHERE groupCode > 0 AND (lblVersion='13O' OR lblVersion='13GO' OR lblVersion='13FO' OR lblVersion='13MO') AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	totalRecordsOasi = CLng(rsDB("totalRecordsOasi"))
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS totalRecordsAspAsi FROM instruments.contact WHERE groupCode > 0 AND (lblVersion='13AR' OR lblVersion='13AG' OR lblVersion='13AF' OR lblVersion='13AM') AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	totalRecordsAspAsi = CLng(rsDB("totalRecordsAspAsi"))
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS totalRecordsAspOasi FROM instruments.contact WHERE groupCode > 0 AND (lblVersion='13AO' OR lblVersion='13AGO' OR lblVersion='13AFO' OR lblVersion='13AMO') AND (dateAdded<='" & formatDate(endDate) & "');", instConn,1,1
	totalRecordsAspOasi = CLng(rsDB("totalRecordsAspOasi"))
	rsDB.Close
	
''	rsDB.Open "SELECT COUNT(ID) AS totalRecordsAsset FROM asset.contact WHERE groupCode > 0 AND lblVersion='13A' AND (dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	rsDB.Open "SELECT COUNT(ID) AS totalRecordsAsset FROM asset.contact WHERE lblVersion='13A' AND (dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	totalRecordsAsset = CLng(rsDB("totalRecordsAsset"))
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS totalRecordsTaskAsset FROM asset.contact WHERE groupCode > 0 AND lblVersion='13TA' AND (dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	totalRecordsTaskAsset = CLng(rsDB("totalRecordsTaskAsset"))
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS totalRecordsPosAsset FROM asset.contact WHERE groupCode > 0 AND lblVersion='13PA' AND (dateAdded<='" & formatDate(endDate) & "');", assetConn,1,1
	totalRecordsPosAsset = CLng(rsDB("totalRecordsPosAsset"))
	rsDB.Close
	
	totalRecordsAsi360 = getPeriodEvaluatorCount("", endDate, 0, "", 0, 1, groupList360)
	
	totalRecordsAspAsi360 = getPeriodAspEvaluatorCount("", endDate, 0, "", 0, 1, groupListAsp360)
	
	totalRecordsTotal = CLng(totalRecordsAsi) + CLng(totalRecordsOasi) + CLng(totalRecordsAspAsi) + CLng(totalRecordsAspOasi) + CLng(totalRecordsAsset) + CLng(totalRecordsTaskAsset) + CLng(totalRecordsPosAsset) + CLng(totalRecordsAsi360) + CLng(totalRecordsAspAsi360)
	                                                                                                                                                                                                                                       
'	All Records in the log.mdb info table
	rsDB.Open "SELECT COUNT(ID) AS infoTableCount FROM log.info WHERE logID > 0;", logConn,1,1
	infoTableCount = CLng(rsDB("infoTableCount"))
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS newInfoTableCount FROM log.info WHERE logID > 0 AND ((dateAdded>'" & formatDate(endDate) & "' AND activeRecord=1) OR (dateDeleted>'" & formatDate(endDate) & "' AND activeRecord=0));", logConn,1,1
	newInfoTableCount = CLng(rsDB("newInfoTableCount"))
	rsDB.Close
	totalGroupCodeTotal = CLng(infoTableCount) - CLng(newInfoTableCount)
	
'	added/deleted records in the log.mdb info table
	'jw rsDB.Open "SELECT DISTINCT COUNT(ID) AS rangeLogTotal FROM info WHERE logID > 0 AND ((dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "' AND activeRecord=true) OR (dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "' AND activeRecord=false));", logConn,1,1
	rsDB.Open "SELECT DISTINCT COUNT(ID) AS rangeLogTotal FROM log.info WHERE logID > 0 AND ((dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "' AND activeRecord=1) OR (dateAdded>='" & formatDate(startDate) & "' AND dateAdded<='" & formatDate(endDate) & "' AND dateDeleted>='" & formatDate(startDate) & "' AND dateDeleted<='" & formatDate(endDate) & "' AND activeRecord=0));", logConn,1,1
	rangeLogTotal = CLng(rsDB("rangeLogTotal"))
	rsDB.Close
	
'	+++++	common html blocks
	iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
	iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"
	
	htmlSpacers =			  "<tr class='tableHeading2'>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='15'><img src='" & getServerImageUrl() & "images/spacer.gif' width='15' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='" & emailTableWidth-535 & "'><img src='" & getServerImageUrl() & "images/spacer.gif' width='" & emailTableWidth-535 & "' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='70' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='60' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='60' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='60' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='60' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='65' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='65' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='60' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='60' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='70' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "</tr>" & chr(10)
	htmlSpacers = ""
	
	htmlColumns = htmlColumns & "<tr>" & chr(10)
	htmlColumns = htmlColumns & "  <td colspan='" & emailColSpan & "' class='col-header'><h3 style='margin:0;padding:0px 0 0 0;'><!--XXtitleXX--></h3></td>" & chr(10)
	htmlColumns = htmlColumns & "</tr>" & chr(10)

	htmlColumns = htmlColumns & "<tr>" & chr(10)
	htmlColumns = htmlColumns & "  <td height='18' colspan='" & emailColSpan-10 & "' class=''></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td><br></td>"
	'htmlColumns = htmlColumns & "  <td class='headings' align='right'>ASI<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings col-odd' align='right'>ASI</td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>OASI</td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings col-odd' align='right'>A-ASI</td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>A-OASI</td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings col-odd' align='right'>ASSET</td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>ASSET-T</td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings col-odd' align='right'>ASSET-P</td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>360</td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings col-odd' align='right'>A-360</td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>Total</td>" & chr(10)
	htmlColumns = htmlColumns & "  <td></td>" & chr(10)
	htmlColumns = htmlColumns & "</tr>" & chr(10)
	
	htmlDivSpacer =			  "<tr><td colspan='" & emailColSpan & "'>"
	htmlDivSpacer = htmlDivSpacer & "</td></tr>" & chr(10)
	
	extraCssHtml = "<style>.headings {	color: #006699;	font-size: 12px; font-family: Arial, Helvetica; font-weight: bold; padding:0 8px 0 0; border-bottom:1px solid #ddd; }</style>"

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

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 23px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 120px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.dayTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 23px; width: 28px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.yearTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 23px; width: 40px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	
	.col-header{
		border-bottom:1px solid #bbb;
		width:100%;
	}
	.col-sub{
		width:240px;
	}
	.rows-data{
		border-bottom:1px solid #ddd;
	}	
	.cols{
		padding:5px 8px 5px 0;
		width: 50px;		
	}
	.col-odd{
		background-color:#efefef;
		border-bottom:1px solid #ddd;
	}
	.col-even{
		background-color:#fff;
		border-bottom:1px solid #ddd;
	}
	.col-total{
		border-top:1px solid #ccc;
	}
	.tableStyle2a{
		border:1px solid #ccc;
		border-radius: 3px;
		padding:6px;
		margin-bottom: 30px;
	}
</style>

</head>

<body leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->
<input type="hidden" name="startDate" value="<%=formatDate(startDate)%>">
<input type="hidden" name="endDate" value="<%=formatDate(endDate)%>">
<input type="hidden" name="check1" value="<%=check1%>">
<input type="hidden" name="check2" value="<%=check2%>">
<input type="hidden" name="check3" value="<%=check3%>">
<input type="hidden" name="check4" value="<%=check4%>">
<input type="hidden" name="check5" value="<%=check5%>">
<input type="hidden" name="check6" value="<%=check6%>">
<input type="hidden" name="check7" value="<%=check7%>">
<input type="hidden" name="check8" value="<%=check8%>">
<input type="hidden" name="check9" value="<%=check9%>">
<input type="hidden" name="check10" value="<%=check10%>">
<input type="hidden" name="errorCount" value="<%=errorCount%>">
<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="100%">
  <tr>
	<td colspan="<%=colspan%>">
<%
'	+++++	Set up html block html
'	Add basePageTitle, pageTitle and pageIconHtml
	reportPageTitle = extraCssHtml
	reportPageTitle = reportPageTitle & "<tr class='heading1'>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td height='26' colspan='" & emailColSpan-1 & "'>" & basePageTitle & pageTitle & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td align='right'>" & pageIconHtml & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "</tr>" & chr(10)
	reportPageTitle = getBlockHtmlOpenTable(emailTableWidth,"tableStyle1a") & reportPageTitle & getBlockHtmlCloseTable()' & "&nbsp;"
		
	autoEmailSubject = application("companyInitials") & " " & pageTitle
	
	dateRangeHtml =	" between " & weekdayName(weekday(startDate)) & " " & monthName(month(startDate)) & " " & day(startDate) & ", " & year(startDate)
	dateRangeHtml = dateRangeHtml & " and " & weekdayName(weekday(endDate)) & " " & monthName(month(endDate)) & " " & day(endDate) & ", " & year(endDate)

	errorCount = 0 ' number of validation errors encountered
	completeReportPage = "" ' reset.  Will contain all report data in html form
	block1Data = "" ' Inventories in date range
	block2Data = "" ' Total Inventory Records
	block3Data = "" ' instruments.txt file in results/dblog/
	block4Data = "" ' Log info
	block5Data = "" ' Validation status
	block6Data = "" ' Reference
	
'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block1Data, Inventories in date range
	block1Data = ""
	'block1Data = block1Data & "<tr>" & chr(10)
	'block1Data = block1Data & "  <td height='22' colspan='" & emailColSpan + 1 & "'>"
	block1aData = "<span style='font-size:12px; font-weight:normal;margin-left:10px;'>Activity from " & dateRangeHtml & "</span>"
	'block1Data = block1Data & "  </td></tr>" & chr(10)
	'block1Data = block1Data & getBlockDivHtml(emailTableWidth,emailColSpan)
	
'	block1Data = block1Data & replace(htmlColumns,"<!--XXtitleXX-->","Inventory Details")
'	block1Data = block1Data & replace(htmlColumns,"<!--XXtitleXX-->","ASI's & OASI's in date range")
	block1Data = block1Data & replace(htmlColumns,"<!--XXtitleXX-->","Inventories " & startDate & " to " & endDate & block1aData)

'	Groups 1 to 8999	
	block1Data = block1Data & "<tr bgColor='#ffffff'>" & chr(10)
	block1Data = block1Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td class='rows-data col-sub'>Group 1 to 8999 Inventories added</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd rows-data'>" & addComma(asiUser) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even rows-data'>" & addComma(oasiUser) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd rows-data'>" & addComma(aspAsiUser) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even rows-data'>" & addComma(aspOasiUser) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd rows-data'>" & addComma(assetUser) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even rows-data'>" & addComma(assetTaskUser) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd rows-data'>" & addComma(assetPosUser) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even rows-data'>" & addComma(asiUser360) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd rows-data'>" & addComma(asiAspUser360) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even rows-data'>" & addComma(totalUser) & "</td>" & chr(10)
	block1Data = block1Data & "  <td>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "</tr>" & chr(10)
'	Groups 9000 to 9998 (Admin series)
	block1Data = block1Data & "<tr bgColor='#ffffff'>" & chr(10)
	block1Data = block1Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td class='rows-data col-sub'>Group 9000 to 9998 Inventories added</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd'>" & addComma(asi9000) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even'>" & addComma(oasi9000) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd'>" & addComma(aspAsi9000) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even'>" & addComma(aspOasi9000) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd'>" & addComma(asset9000) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col col-even'>" & addComma(assetTask9000) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd'>" & addComma(assetPos9000) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col col-even'>" & addComma(asi9000_360) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd'>" & addComma(aspAsi9000_360) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even'>" & addComma(total9000) & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='5' height='10'></td>" & chr(10)
	block1Data = block1Data & "  <td>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "</tr>" & chr(10)
'	Group 9999 (Web visitors)
	block1Data = block1Data & "<tr bgColor='#ffffff'>" & chr(10)
	block1Data = block1Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td class='rows-data col-sub'>Group 9999 Inventories added</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd'>" & addComma(asi9999) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even'>" & addComma(oasi9999) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd'>" & addComma(aspAsi9999) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even'>" & addComma(aspOasi9999) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd'>" & addComma(asset9999) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even'>" & addComma(assetTask9999) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd'>" & addComma(assetPos9999) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even'>" & addComma(asi9999_360) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd'>" & addComma(aspAsi9999_360) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even'>" & addComma(total9999) & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='5' height='10'></td>" & chr(10)
	block1Data = block1Data & "  <td>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "</tr>" & chr(10)
'	DeActivated Group 1 to 9999 Inventories
	block1Data = block1Data & "<tr bgColor='#ffffff'>" & chr(10)
	block1Data = block1Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td class='rows-data col-sub'>De-activated records</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd'>-" & addComma(rangeAsiDeActivated) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even'>-" & addComma(rangeOasiDeActivated) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd'>-" & addComma(rangeAspAsiDeActivated) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even'>-" & addComma(rangeAspOasiDeActivated) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd'>-" & addComma(rangeAssetDeActivated) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even'>-" & addComma(rangeTaskAssetDeActivated) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd'>-" & addComma(rangePosAssetDeActivated) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even'>-" & addComma(rangeAsiDeActivated360) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd'>-" & addComma(rangeAspAsiDeActivated360) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even'>-" & addComma(rangeTotalDeActivated) & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='5' height='10'></td>" & chr(10)
	block1Data = block1Data & "  <td>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "</tr>" & chr(10)
		
	rangeAsiTotal = CLng(asiUser)+CLng(asi9000)+CLng(asi9999)-CLng(rangeAsiDeActivated)
	rangeOasiTotal = CLng(oasiUser)+CLng(oasi9000)+CLng(oasi9999)-CLng(rangeOasiDeActivated)
	rangeAspAsiTotal = CLng(aspAsiUser)+CLng(aspAsi9000)+CLng(aspAsi9999)-CLng(rangeAspAsiDeActivated)
	rangeAspOasiTotal = CLng(aspOasiUser)+CLng(aspOasi9000)+CLng(aspOasi9999)-CLng(rangeAspOasiDeActivated)
	rangeAssetTotal = CLng(assetUser)+CLng(asset9000)+CLng(asset9999)-CLng(rangeAssetDeActivated)
	rangeTaskAssetTotal = CLng(assetTaskUser)+CLng(assetTask9000)+CLng(assetTask9999)-CLng(rangeTaskAssetDeActivated)
	rangePosAssetTotal = CLng(assetPosUser)+CLng(assetPos9000)+CLng(assetPos9999)-CLng(rangePosAssetDeActivated)
	rangeAsiTotal360 = CLng(asiUser360)+CLng(asi9000_360)+CLng(asi9999_360)-CLng(rangeAsiDeActivated360)
	rangeAspAsiTotal360 = CLng(aspAsiUser360)+CLng(aspAsi9000_360)+CLng(aspAsi9999_360)-CLng(rangeAspAsiDeActivated360)
	rangeTotalTotal = CLng(totalUser)+CLng(total9000)+CLng(total9999)-CLng(rangeTotalDeActivated)
	
	check1 = false
	check2 = false
	check3 = false
	check4 = false
	check5 = false
	check6 = false
	check7 = false
	check8 = false
	check9 = false
	check10 = false
	if CLng(rangeAllAsi)-CLng(rangeAsiDeActivated) = CLng(rangeAsiTotal) then check1 = true
	if CLng(rangeAllOasi)-CLng(rangeOasiDeActivated) = CLng(rangeOasiTotal) then check2 = true
	if CLng(rangeAllAspAsi)-CLng(rangeAspAsiDeActivated) = CLng(rangeAspAsiTotal) then check3 = true
	if CLng(rangeAllASpOasi)-CLng(rangeAspOasiDeActivated) = CLng(rangeAspOasiTotal) then check4 = true
	if CLng(rangeAllAsset)-CLng(rangeAssetDeActivated) = CLng(rangeAssetTotal) then check5 = true
	if CLng(rangeAllTaskAsset)-CLng(rangeTaskAssetDeActivated) = CLng(rangeTaskAssetTotal) then check6 = true
	if CLng(rangeAllPosAsset)-CLng(rangePosAssetDeActivated) = CLng(rangePosAssetTotal) then check7 = true
	if CLng(rangeAllAsi360)-CLng(rangeAsiDeActivated360) = CLng(rangeAsiTotal360) then check8 = true
	if CLng(rangeAllAspAsi360)-CLng(rangeAspAsiDeActivated360) = CLng(rangeAspAsiTotal360) then check9 = true
	if CLng(rangeAllTotal)-CLng(rangeTotalDeActivated) = CLng(rangeTotalTotal) then check10 = true
	check1Status = iconCheck
	if not check1 or not check2 or not check3 or not check4 or not check5 or not check6 or not check7 or not check8 or not check9 or not check10 then
		check1Status = iconEx
		errorCount = errorCount + 1
	end if
	
'	Total Group 1 to 9999 Records
	block1Data = block1Data & "<tr>" & chr(10)
	block1Data = block1Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block1Data = block1Data & "  <td class='rows-data col-sub col-total'>Total Inventory activity <font class='fontSmall'>(new/deleted)</font></td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd col-total'>" & showCheck(rangeAsiTotal,check1) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even col-total'>" & showCheck(rangeOasiTotal,check2) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd col-total'>" & showCheck(rangeAspAsiTotal,check3) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even col-total'>" & showCheck(rangeAspOasiTotal,check4) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd col-total'>" & showCheck(rangeAssetTotal,check5) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even col-total'>" & showCheck(rangeTaskAssetTotal,check6) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd col-total'>" & showCheck(rangePosAssetTotal,check7) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even col-total'>" & showCheck(rangeAsiTotal360,check8) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-odd col-total'>" & showCheck(rangeAspAsiTotal360,check9) & "</td>" & chr(10)
	block1Data = block1Data & "  <td align='right' class='cols col-even col-total' style='background-color:#ccc; border:#ccc solid 1px;'>" & showCheck(rangeTotalTotal,check10) & "</td>" & chr(10)
'	block1Data = block1Data & "  <td align='right'>" & showCheck(rangeAsiTotal360,check8) & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='20' height='0'></td>" & chr(10)
'	block1Data = block1Data & "  <td align='right'>" & showCheck(rangeAspAsiTotal360,check9) & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='20' height='0'></td>" & chr(10)
'	block1Data = block1Data & "  <td align='right' style='background-color:#eeeeee; border:#eeeeee solid 1px;'>" & showCheck(rangeTotalTotal,check10) & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='5' height='10'></td>" & chr(10)
	block1Data = block1Data & "  <td>" & check1Status & "</td>" & chr(10)
	block1Data = block1Data & "</tr>" & chr(10)
	
'	Assemble block1 table
	block1Data = getBlockHtmlOpenTable(emailTableWidth,"") & htmlSpacers & block1Data & getBlockHtmlCloseTable()' & "&nbsp;"


'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block2Data, all Inventories
	block2Data = replace(htmlColumns,"<!--XXtitleXX-->","Inventories 1/1/1980 to " & endDate) ' ASI, OASI, Totals
		
	totalAsiTotal = CLng(totalAsi)+CLng(totalComAsi)-CLng(totalAsiDeActivated)
	totalOasiTotal = CLng(totalOasi)+CLng(totalComOasi)-CLng(totalOasiDeActivated)
	totalAspAsiTotal = CLng(totalAspAsi)+CLng(totalComAsi)-CLng(totalAspAsiDeActivated)
	totalAspOasiTotal = CLng(totalAspOasi)+CLng(totalComOasi)-CLng(totalAspOasiDeActivated)
	totalAssetTotal = CLng(totalAsset)-CLng(totalAssetDeActivated)
	totalTaskAssetTotal = CLng(totalTaskAsset)-CLng(totalTaskAssetDeActivated)
	totalPosAssetTotal = CLng(totalPosAsset)-CLng(totalPosAssetDeActivated)
	totalAsiTotal360 = CLng(totalAsi360)-CLng(totalAsiDeActivated360)
	totalAspAsiTotal360 = CLng(totalAspAsi360)-CLng(totalAspAsiDeActivated360)
	totalTotalTotal = CLng(totalTotal)+CLng(totalCom)-CLng(totalTotalDeActivated)
	
	check1 = false
	check2 = false
	check3 = false
	check4 = false
	check5 = false
	check6 = false
	check7 = false
	check8 = false
	check9 = false
	check10 = false
	if CLng(totalRecordsAsi)-CLng(totalAsiDeActivated) = CLng(totalAsiTotal) then check1 = true
	if CLng(totalRecordsOasi)-CLng(totalOasiDeActivated) = CLng(totalOasiTotal) then check2 = true
	if CLng(totalRecordsAspAsi)-CLng(totalAspAsiDeActivated) = CLng(totalAspAsiTotal) then check3 = true
	if CLng(totalRecordsAspOasi)-CLng(totalAspOasiDeActivated) = CLng(totalAspOasiTotal) then check4 = true
	if CLng(totalRecordsAsset)-CLng(totalAssetDeActivated) = CLng(totalAssetTotal) then check5 = true
	if CLng(totalRecordsTaskAsset)-CLng(totalTaskAssetDeActivated) = CLng(totalTaskAssetTotal) then check6 = true
	if CLng(totalRecordsPosAsset)-CLng(totalPosAssetDeActivated) = CLng(totalPosAssetTotal) then check7 = true
	if CLng(totalRecordsAsi360)-CLng(totalAsiDeActivated360) = CLng(totalAsiTotal360) then check8 = true
	if CLng(totalRecordsAspAsi360)-CLng(totalAspAsiDeActivated360) = CLng(totalAspAsiTotal360) then check9 = true
	if CLng(totalRecordsTotal)-CLng(totalTotalDeActivated) = CLng(totalTotalTotal) then check10 = true
	check1Status = iconCheck
	if not check1 or not check2 or not check3 or not check4 or not check5 or not check6 or not check7 or not check8 or not check9 or not check10 then
		check1Status = iconEx
		errorCount = errorCount + 1
	end if

'	Total Inventory Records
	block2Data = block2Data & "<tr bgColor='#ffffff'>" & chr(10)
	block2Data = block2Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td class='rows-data col-sub'>Total Inventory Records</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-odd'>" & addComma(totalRecordsASI) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-even'>" & addComma(totalRecordsOasi) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-odd'>" & addComma(totalRecordsAspASI) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-even'>" & addComma(totalRecordsAspOasi) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-odd'>" & addComma(totalRecordsAsset) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-even'>" & addComma(totalRecordsTaskAsset) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-odd'>" & addComma(totalRecordsPosAsset) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-even'>" & addComma(totalRecordsASI360) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-odd'>" & addComma(totalRecordsAspASI360) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-even'>" & addComma(totalRecordsTotal) & "</td>" & chr(10)
'	block2Data = block2Data & "  <td align='right'>" & addComma(totalRecordsTotal) & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='5' height='10'></td>" & chr(10)
	block2Data = block2Data & "  <td>&nbsp;</td>" & chr(10)
	block2Data = block2Data & "</tr>" & chr(10)
	
'	DeActivated Group 1 to 9999 Inventories
	block2Data = block2Data & "<tr bgColor='#ffffff'>" & chr(10)
	block2Data = block2Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td>De-activated records</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-odd'>-" & addComma(totalAsiDeActivated) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-even'>-" & addComma(totalOasiDeActivated) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-odd'>-" & addComma(totalAspAsiDeActivated) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-even'>-" & addComma(totalAspOasiDeActivated) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-odd'>-" & addComma(totalAssetDeActivated) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-even'>-" & addComma(totalTaskAssetDeActivated) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-odd'>-" & addComma(totalPosAssetDeActivated) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-even'>-" & addComma(totalAsiDeActivated360) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-odd'>-" & addComma(totalAspAsiDeActivated360) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-even'>-" & addComma(totalTotalDeActivated) & "</td>" & chr(10)
'	block2Data = block2Data & "  <td align='right'>-" & addComma(totalTotalDeActivated) & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='5' height='10'></td>" & chr(10)
	block2Data = block2Data & "  <td>&nbsp;</td>" & chr(10)
	block2Data = block2Data & "</tr>" & chr(10)
	
'	Active Group 1 to 9999 Records
	block2Data = block2Data & "<tr>" & chr(10)
	block2Data = block2Data & "  <td height='20'>&nbsp;</td>" & chr(10)
	block2Data = block2Data & "  <td>Total Active Inventory Records</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-odd col-total'>" & showCheck(totalAsiTotal,check1) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-even col-total'>" & showCheck(totalOasiTotal,check2) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-odd col-total'>" & showCheck(totalAspAsiTotal,check3) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-even col-total'>" & showCheck(totalAspOasiTotal,check4) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-odd col-total'>" & showCheck(totalAssetTotal,check5) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-even col-total'>" & showCheck(totalTaskAssetTotal,check6) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-odd col-total'>" & showCheck(totalPosAssetTotal,check7) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-even col-total'>" & showCheck(totalAsiTotal360,check8) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right' class='cols col-odd col-total'>" & showCheck(totalAspAsiTotal360,check9) & "</td>" & chr(10)
	block2Data = block2Data & "  <td align='right'  class='cols col-total' style='background-color:#ccc; border:#ccc solid 1px;'>" & showCheck(totalTotalTotal,check10) & "</td>" & chr(10)
'	block2Data = block2Data & "  <td align='right' style='background-color:#cccccc; border:#333333 solid 1px;'>" & showCheck(totalTotalTotal,check10) & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='5' height='10'></td>" & chr(10)
	block2Data = block2Data & "  <td>" & check1Status & "</td>" & chr(10)
	block2Data = block2Data & "</tr>" & chr(10)
	
'	Assemble block2 table
	block2Data = getBlockHtmlOpenTable(emailTableWidth,"") & htmlSpacers & block2Data & getBlockHtmlCloseTable()' & "&nbsp;"


'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block3Data, Look for instruments.txt file in results/dblog/

	if urlWeek = "last" then

		block3Data = block3Data & replace(htmlColumns,"<!--XXtitleXX-->","Inventory Data Validation")
		
		set fs = CreateObject("Scripting.FileSystemObject")
		if fs.fileExists(serverLogFileName) then

			set f = fs.OpenTextFile( serverLogFileName , 1 )' ForReading = 1, ForWriting = 2, ForAppending = 8
			do while not f.atEndOfStream ' get last line in file
				lastLine = f.readLine
				if left(lastLine,len(cStr(cdate(endDate)-7))) = cStr(cdate(endDate)-7) then exit do
			loop
			set f = nothing
			'response.write "<br>cdate-7=" & cStr(cdate(endDate)-7) & ", enddate=" & cStr(cdate(endDate)) 'jwtest
			'response.write "<br>serverLogFileName: " & serverLogFileName 'jwtest
			
			fieldCount = 12
			dim logArray
			testLogArray = split(lastLine,",")
			testLogArraySize = ubound(testLogArray)+1
			rangeAsiLineTotal360=-1
			'response.write "<br>testLogArraySize=" & testLogArraySize & ", fieldCount=" & fieldCount 'jwtest
			if testLogArraySize < fieldCount then
				'create correct last line the first time the change is applied
'				qendDate=cStr(testLogArray(0))
'				rangeAsiLineTotal360 = getPeriodEvaluatorCount("", qendDate, 0, "", 0, 1, groupList360)
'				if rangeAsiLineTotal360 < 0 or rangeAsiLineTotal360 = "" then rangeAsiLineTotal360 = 0
'				rangeAsiLineDeActivated360 = getPeriodEvaluatorCount("", qendDate, 0, "", 1, 0, groupList360)
'				if rangeAsiLineDeActivated360 < 0 or rangeAsiLineDeActivated360 = "" then rangeAsiLineDeActivated360 = 0
'				rangeAsiLineTotal360 = rangeAsiLineTotal360 - rangeAsiLineDeActivated360
				'shift (4) and (5) to (5) and (6) and insert 360 into (4)
'				lastLine = cDate(cStr(testLogArray(0))) & "," & testLogArray(1) & "," & testLogArray(2) & "," & testLogArray(3) & "," & cStr(rangeAsiLineTotal360) & "," & testLogArray(4) & "," & testLogArray(5)
				'lastLine = lastLine & ","
				lastLine = cDate(cStr(testLogArray(0))) & "," & testLogArray(1) & "," & testLogArray(2) & "," & rangeAspAsiTotal & "," & rangeAspOasiTotal & "," & testLogArray(3) & "," & rangeTaskAssetTotal & "," & rangePosAssetTotal & "," & testLogArray(4) & "," & rangeAspAsiTotal360 & "," & testLogArray(5) & "," & testLogArray(6)
			end if
			logArray = split(lastLine,",",fieldCount,1)
			'testLogArray = split(lastLine,",") 'jwtest
			'testLogArraySize = ubound(testLogArray)+1 'jwtest
			'response.write "<br>testLogArraySize=" & testLogArraySize & ", fieldCount=" & fieldCount 'jwtest
			'response.end 'jwtest
'   date   , asi , oasi , asset , 360 , total , group			
'    0     ,  1  ,   2  ,    3  ,  4  ,   5   ,  6
'10/19/2013,27153, 3600 ,   158 ,  90 , 31040 , 1218
'			0=endDate
'			1=totalAsiTotal
'			2=totalOasiTotal
'			3=totalAssetTotal
'			4=totalAsiTotal360
'			5=totalTotalTotal -- was 4!
'			6=totalGroupCodeTotal -  to be used in a later routine -- was 5!

'	rangeAsiTotal = asiUser+asi9000+asi9999-rangeAsiDeActivated
'	rangeOasiTotal = oasiUser+oasi9000+oasi9999-rangeOasiDeActivated
'	rangeAspAsiTotal = aspAsiUser+aspAsi9000+aspAsi9999-rangeAspAsiDeActivated
'	rangeAspOasiTotal = aspOasiUser+aspOasi9000+aspOasi9999-rangeAspOasiDeActivated
'	rangeAssetTotal = assetUser+asset9000+asset9999-rangeAssetDeActivated
'	rangeTaskAssetTotal = assetTaskUser+assetTask9000+assetTask9999-rangeTaskAssetDeActivated
'	rangePosAssetTotal = assetPosUser+assetPos9000+assetPos9999-rangePosAssetDeActivated
'	rangeAsiTotal360 = asiUser360+asi9000_360+asi9999_360-rangeAsiDeActivated360
'	rangeAspAsiTotal360 = aspAsiUser360+aspAsi9000_360+aspAsi9999_360-rangeAspAsiDeActivated360
'	rangeTotalTotal = totalUser+total9000+total9999-rangeTotalDeActivated

			if uBound(logArray) = fieldCount-1 then ' array starts at 0
				if isDate(logArray(0)) then
					if cDate(logArray(0)) = cDate(cdate(endDate)-7) then ' ok
'						Replace log 'total' with sum of ASI, OASI, ASSET, AND 360 inventories
'						logArray(5) = cDbl(logArray(1)) + cDbl(logArray(2)) + cDbl(logArray(3)) + cDbl(logArray(4))
'						Records totals up to startWeek
						block3Data = block3Data & "<tr>" & chr(10)
						block3Data = block3Data & "  <td height='20'>&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td class='rows-data col-sub'>Instruments.txt log file " & logArray(0) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-odd' align='right'>" & addComma(logArray(1)) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-even' align='right'>" & addComma(logArray(2)) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-odd' align='right'>" & addComma(logArray(3)) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-even' align='right'>" & addComma(logArray(4)) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-odd' align='right'>" & addComma(logArray(5)) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-even' align='right'>" & addComma(logArray(6)) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-odd' align='right'>" & addComma(logArray(7)) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-even' align='right'>" & addComma(logArray(8)) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-odd' align='right'>" & addComma(logArray(9)) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-even' align='right'>" & addComma(logArray(10)) & "</td>" & chr(10)
'						block3Data = block3Data & "  <td align='right'>" & addComma(logArray(10)) & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='5' height='10'></td>" & chr(10)
						block3Data = block3Data & "  <td>&nbsp;</td>" & chr(10)
						block3Data = block3Data & "</tr>" & chr(10)
'						Recent activity
						block3Data = block3Data & "<tr>" & chr(10)
						block3Data = block3Data & "  <td height='20'>&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td class='rows-data col-sub'>" & startDate & " to " & endDate & " activity <font class='fontSmall'>(new/deleted)</font></td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-odd' align='right'>" & addComma(rangeAsiTotal) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-even' align='right'>" & addComma(rangeOasiTotal) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-odd' align='right'>" & addComma(rangeAspAsiTotal) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-even' align='right'>" & addComma(rangeAspOasiTotal) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-odd' align='right'>" & addComma(rangeAssetTotal) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-even' align='right'>" & addComma(rangeTaskAssetTotal) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-odd' align='right'>" & addComma(rangePosAssetTotal) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-even' align='right'>" & addComma(rangeAsiTotal360) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-odd' align='right'>" & addComma(rangeAspAsiTotal360) & "</td>" & chr(10)
						block3Data = block3Data & "  <td class='cols col-even' align='right' style='background-color:#ffffff; border:#ffffff solid 1px;'>" & addComma(rangeTotalTotal) & "</td>" & chr(10)
'						block3Data = block3Data & "  <td align='right' style='background-color:#ffffff; border:#ffffff solid 1px;'>" & addComma(rangeTotalTotal) & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='5' height='10'></td>" & chr(10)
						block3Data = block3Data & "  <td>&nbsp;</td>" & chr(10)
						block3Data = block3Data & "</tr>" & chr(10)

						validateAsiTotal = logArray(1) + rangeAsiTotal
						validateOasiTotal = logArray(2) + rangeOasiTotal
						validateAspAsiTotal = logArray(3) + rangeAspAsiTotal
						validateAspOasiTotal = logArray(4) + rangeAspOasiTotal
						validateAssetTotal = logArray(5) + rangeAssetTotal
						validateTaskAssetTotal = logArray(6) + rangeTaskAssetTotal
						validatePosAssetTotal = logArray(7) + rangePosAssetTotal
						validateAsiTotal360 = logArray(8) + rangeAsiTotal360
						validateAspAsiTotal360 = logArray(9) + rangeAspAsiTotal360
						validateTotalTotal = logArray(10) + rangeTotalTotal
	
						check1 = false
						check2 = false
						check3 = false
						check4 = false
						check5 = false
						check6 = false
						check7 = false
						check8 = false
						check9 = false
						check10 = false
						if totalAsiTotal = validateAsiTotal then check1 = true
						if totalOasiTotal = validateOasiTotal then check2 = true
						if totalAspAsiTotal = validateAspAsiTotal then check3 = true
						if totalAspOasiTotal = validateAspOasiTotal then check4 = true
						if totalAssetTotal = validateAssetTotal then check5 = true
						if totalTaskAssetTotal = validateTaskAssetTotal then check6 = true
						if totalPosAssetTotal = validatePosAssetTotal then check7 = true
						if totalAsiTotal360 = validateAsiTotal360 then check8 = true
						if totalAapAsiTotal360 = validateAspAsiTotal360 then check9 = true
						if totalTotalTotal = validateTotalTotal then check10 = true
						check1Status = iconCheck
						if not check1 or not check2 or not check3 or not check4 or not check5 or not check6 or not check7 or not check8 or not check9 or not check10 then
							check1Status = iconEx
							errorCount = errorCount + 1
						end if
				
'						Validated records
						block3Data = block3Data & "<tr bgColor='#eeeeee'>" & chr(10)
						block3Data = block3Data & "  <td height='20'>&nbsp;</td>" & chr(10)
						block3Data = block3Data & "  <td>Validated Inventory records</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & showCheck(validateAsiTotal,check1) & "</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & showCheck(validateOasiTotal,check2) & "</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & showCheck(validateAspAsiTotal,check3) & "</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & showCheck(validateAspOasiTotal,check4) & "</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & showCheck(validateAssetTotal,check5) & "</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & showCheck(validateTaskAssetTotal,check6) & "</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & showCheck(validatePosAssetTotal,check7) & "</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & showCheck(validateAsiTotal360,check8) & "</td>" & chr(10)
						block3Data = block3Data & "  <td align='right'>" & showCheck(validateAspAsiTotal360,check9) & "</td>" & chr(10)
						block3Data = block3Data & "  <td align='right' style='background-color:#cccccc; border:#333333 solid 1px;'>" & showCheck(validateTotalTotal,check10) & "</td>" & chr(10)
'						block3Data = block3Data & "  <td align='right' style='background-color:#cccccc; border:#333333 solid 1px;'>" & showCheck(validateTotalTotal,check10) & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='5' height='10'></td>" & chr(10)
						block3Data = block3Data & "  <td>" & check1Status & "</td>" & chr(10)
						block3Data = block3Data & "</tr>" & chr(10)							
						
						block3Data = block3Data & addNote(check10,"The Validated Inventory records count (" & validateTotalTotal & ") should match the Total Active Inventory Records (" & totalTotalTotal & ")",emailColSpan)
						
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
				f.writeLine("0=endDate,1=totalAsiTotal,2=totalOasiTotal,3=totalAspAsiTotal,4=totalAspOasiTotal,5=totalAssetTotal,6=totalTaskAssetTotal,7=totalPosAssetTotal,8=totalAsiTotal360,9=totalAspAsiTotal360,10=totalTotalTotal,11=totalGroupCodeTotal")
				f.writeLine(endDate-7 & ",0,0,0,0,0,0,0,0,0,0,0")
				set f = nothing
			
		end if ' fs.fileExists(serverLogFilePath)

		set fs = nothing
		
		block3Info = "<tr><td height='22' colspan='" & emailColSpan + 1 & "' >" & block3Info & "</td></tr>" & chr(10)
	
'		Assemble block3 table
		block3Data = getBlockHtmlOpenTable(emailTableWidth,"") & htmlSpacers & block3Data & block3Info & getBlockHtmlCloseTable()' & "&nbsp;"


'		++++++++++++++++++++++++++++++++++++++++
'		+++++	Create block4Data, Log info
		block4Data = replace(htmlColumns,"<!--XXtitleXX-->","Group Log Data Validation") ' Log Totals
		block4Data = replace(block4Data,"A-360","")
		block4Data = replace(block4Data,"360","")
		block4Data = replace(block4Data,"ASSET-T","")
		block4Data = replace(block4Data,"ASSET-P","")
		block4Data = replace(block4Data,"ASSET","")
		block4Data = replace(block4Data,"A-OASI","")
		block4Data = replace(block4Data,"A-ASI","")
		block4Data = replace(block4Data,"OASI","")
		block4Data = replace(block4Data,"ASI","")

'		All group log entries
		block4Data = block4Data & "<tr bgColor='#ffffff'>" & chr(10)
		block4Data = block4Data & "  <td height='20'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td>Instruments.txt log file " & logArray(0) & "</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>" & addComma(logArray(11)) & "</td>" & chr(10)
'		block4Data = block4Data & "  <td align='right'>" & addComma(logArray(11)) & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='5' height='10'></td>" & chr(10)
		block4Data = block4Data & "  <td>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "</tr>" & chr(10)
'		Recent activity
		block4Data = block4Data & "<tr bgColor='#ffffff'>" & chr(10)
		block4Data = block4Data & "  <td height='20'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td>" & startDate & " to " & endDate & " activity</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>" & addComma(rangeLogTotal) & "</td>" & chr(10)
'		block4Data = block4Data & "  <td align='right'>" & addComma(rangeLogTotal) & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='5' height='10'></td>" & chr(10)
		block4Data = block4Data & "  <td>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "</tr>" & chr(10)
		
		validateLogTotal = logArray(11) + CLng(rangeLogTotal)
	
		check1 = false
		if totalGroupCodeTotal = validateLogTotal then check1 = true
		check1Status = iconCheck
		if not check1 then
			check1Status = iconEx
			errorCount = errorCount + 1
		end if
				
'		Validated records
		block4Data = block4Data & "<tr bgColor='#eeeeee'>" & chr(10)
		block4Data = block4Data & "  <td height='20'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td>Validated Log records</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right'>&nbsp;</td>" & chr(10)
		block4Data = block4Data & "  <td align='right' style='background-color:#cccccc; border:#333333 solid 1px;'>" & showCheck(validateLogTotal,check1) & "</td>" & chr(10)
'		block4Data = block4Data & "  <td align='right' style='background-color:#cccccc; border:#333333 solid 1px;'>" & showCheck(validateLogTotal,check1) & "<img src='" & getServerImageUrl() & "images/spacer.gif' width='5' height='10'></td>" & chr(10)
		block4Data = block4Data & "  <td>" & check1Status & "</td>" & chr(10)
		block4Data = block4Data & "</tr>" & chr(10)							
						
		block4Data = block4Data & addNote(check1,"The Validated Log records count (" & validateLogTotal & ") should match the Total Group Log entries (" & totalGroupCodeTotal & ")",emailColSpan)

'		Assemble block4 table
		block4Data = getBlockHtmlOpenTable(emailTableWidth,"") & htmlSpacers & block4Data & block3Info & getBlockHtmlCloseTable()' & "&nbsp;"

	end if ' urlWeek = "last" then

'		++++++++++++++++++++++++++++++++++++++++
'		+++++	Create block5Data, Validation status
		block5Data = block5Data & "<tr bgColor='#ffffff'>" & chr(10)
		block5Data = block5Data & "  <td colspan='" & emailColSpan & "' style='background-color:#eee;'>&nbsp;<br>"
		if errorCount = 0 then ' no errors
			block5Data = block5Data & iconCheck & "&nbsp;<b>Database activity validated and correct.</b>"		
			else
				block5Data = block5Data & iconEx & "&nbsp;<b>" & errorCount & " validation error(s) was found.</b>" & check1
				block5Data = block5Data & "<br>&nbsp;<br>Please <a href='mailto:" & application("adminEmail") & "?subject=ASI DB activity validation error' class='linkMed'>contact the webmaster</a> and report this issue immediately."
		end if

'		Updated Group 1 to 9999 Inventories		
		block5Data = block5Data & "<br>&nbsp;<br>Database record activity:&nbsp;" & addComma(CLng(rangeAsiOasiUpdated)+CLng(rangeAssetUpdated)+CLng(rangeTaskAssetUpdated)+CLng(rangePosAssetUpdated)+CLng(range360Updated)+CLng(rangeAsp360Updated)) & " updated, " & addComma(CLng(totalUser)+CLng(total9000)+CLng(total9999)) & " added, " & addComma(rangeTotalDeActivated) & " de-activated"

		'block5Data = block5Data & "  <td></td>" & chr(10)
		block5Data = block5Data & "</tr>" & chr(10)	

'		Assemble block5 table
		block5Data = getBlockHtmlOpenTable(emailTableWidth,"") & block5Data & getBlockHtmlCloseTable()' & "&nbsp;"

'		++++++++++++++++++++++++++++++++++++++++
'		+++++	Create block6Data, Reference
		block6Data = "<tr class='fontMed'><td>&nbsp;<br />&nbsp;<br /></td>"
		block6Data = block6Data & "<tr class='fontMed'>"
		block6Data = block6Data & "  <td colspan='" & emailColSpan & "'><img src='https://assess.connectiveleadership.com/images/spacer_h1.gif' width='600' height='2'></td>"
		block6Data = block6Data & "</tr>"
		block6Data = block6Data & replace(htmlColumns,"<!--XXtitleXX-->","Reference") ' Reference
		block6Data = replace(block6Data,"A-360","")
		block6Data = replace(block6Data,"360","")
		block6Data = replace(block6Data,"ASSET-T","")
		block6Data = replace(block6Data,"ASSET-P","")
		block6Data = replace(block6Data,"ASSET","")
		block6Data = replace(block6Data,"A-OASI","")
		block6Data = replace(block6Data,"A-ASI","")
		block6Data = replace(block6Data,"OASI","")
		block6Data = replace(block6Data,"ASI","")
		block6Data = replace(block6Data,"Total","")
		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>"
		block6Data = block6Data & "<div style='width:" & emailTableWidth & ";'>"
		block6Data = block6Data & "<p font-size='-1'>"
		block6Data = block6Data & "<ul>"
		block6Data = block6Data & "<li>"
		block6Data = block6Data & "Section 1: (Inventories in date range)<ul><li>Inventory types added during the date period from contact table"
		block6Data = block6Data & "</li><li>"
		block6Data = block6Data & "Section 1 separates the contact table into groups based on group code, de-activated status, and filtered by date added within the date values"
		block6Data = block6Data & "</li></ul>"
		block6Data = block6Data & "</li><li>"
		block6Data = block6Data & "Section 2: (Total Inventory Records)<ul><li>All inventory types added from contact table"
		block6Data = block6Data & "</li><li>"
		block6Data = block6Data & "Section 2 does that same separation as Section 1 except it doesn't split it up based on group code or filter it by the date added"
		block6Data = block6Data & "</li></ul>"
		block6Data = block6Data & "</li><li>"
		block6Data = block6Data & "Section 3: (Inventory Data Validation)<ul><li>Totals from the last log file entry which should include the inventory types added last week and the total of all inventory types added (/results/dblog/instruments.txt) from contact table"
		block6Data = block6Data & "</li><li>Section 3 gets part of the information from the instruments.txt entry and the contact table based on inventory type and filtered by date added within the date values"
		block6Data = block6Data & "</li><li>Section 3's total section comes specifically from the last instruments.txt entry and the weekly section from the contact table"
		block6Data = block6Data & "</li></ul>"
		block6Data = block6Data & "</li><li>"
		block6Data = block6Data & "Section 4: (Group Log Data Validation)<ul><li>All inventory types that were logged and inventory types logged during the date period (/results/dblog/instruments.txt) from info table"
		block6Data = block6Data & "</li><li>Section 4's total section comes from the group count in the last instruments.txt entry"
		block6Data = block6Data & "</li><li>Section 4's week section comes from the group count within the info table filtered by the date added for an active record or the date added as well as the date deleted or an inactive record"
		block6Data = block6Data & "</li><li>"
		block6Data = block6Data & "Because section 1 selects the inventory versions from the contact table and section 4 selects the group code from the log table, which can also contain deleted groups, the values aren't guaranteed to be equal"
		block6Data = block6Data & "</li></ul>"
		block6Data = block6Data & "</li>"
		block6Data = block6Data & "</ul>"
		block6Data = block6Data & "</p>"
		block6Data = block6Data & "</div><br />"
		block6Data = block6Data & "</td></tr>"

'		Assemble block6 table
		block6Data = getBlockHtmlOpenTable(emailTableWidth,"") & htmlSpacers & block6Data & getBlockHtmlCloseTable()' & "&nbsp;"

'	+++++++++++++++++++++++++++++++++++++++
'	+++++	Create report options form html for admin page
	reportFormOpenHtml =					  "<form method='post' action='" & frameName & ".asp?week=" & urlWeek & "&month=" & urlMonth & "&year=" & urlYear & "' name='reportForm' id='reportForm'>" & chr(10)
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
	
	newDateFormHtml = newDateFormHtml & "<tr>" & chr(10)
	newDateFormHtml = newDateFormHtml & "  <td colspan='" & colSpan & "' align='center'>|  "
	for c = 1 to 12
		newDateFormHtml = newDateFormHtml & "<a href='javascript:setMonths(" & c & "," & day(dateSerial(year(date()),c+1,0)) & ");' class='linkSmall'>" & monthName(c,1) & "</a>  |  "
	next
	newDateFormHtml = newDateFormHtml & "</td></tr>" & chr(10)
'	newDateFormHtml = newDateFormHtml & getBlockCrLfHtml(colSpan)
	
'	+++++	Create email report to an address form html for admin page
	emailFormHtml = makeEmailFormHtml(ID,frameName,emailColSpan,singleEmail,singleEmailSubject,singleEmailBody) ' functions_formatting
'	+++++++++++++++++++++++++++++
'	+++++	Create html for all pages
	completeReportPage =  block5Data & block1Data & block2Data & block3Data & block4Data + block6Data
	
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
'			if sendEmail(singleEmail, Application("mainEmail"),singleEmailSubject,htmlEmailMessage,0) then msgCode = 2 ' report emailed ' '						+++++	Email copy of report to the site admin
''			if sendEmail(singleEmail, Application("mainEmail"),singleEmailSubject,htmlEmailMessage,0) then msgCode = 2 ' report emailed ' '			+++++	Email copy of report to the site admin
'			if sendEmail("tech@connectiveleadership.com", Application("mainEmail"),singleEmailSubject,htmlEmailMessage,0) then msgCode = 2 ' report emailed ' '			+++++	Email copy of report to the site admin
'			call sendEmail(jwEmail, jwEmail,singleEmailSubject,htmlEmailMessage,0) ' report emailed ' ssi/functions_formatting
'			call sendEmail(application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting
			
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

'	+++++	Display message text if needed
	if msgText <> "" then
		Response.Write("</td></tr>")
		call displayMsg(msgText) ' functions_extras
		Response.Write("<tr><td colspan='" & colSpan & "' align='center'>" & chr(10))
	end if
	
	if autoCreate and urlWeek = "last" then ' do scheduled task 
'		update instruments.txt log file
'		Auto email report to adminEmail

'		if weekDay(date()) = 1 then ' 2=monday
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

			end if ' fs.fileExists(serverLogFileName)
			
			if cDate(logDate) <> endDate then ' add info to log
				set f = fs.OpenTextFile( serverLogFileName , 8 ,true )' ForReading = 1, ForWriting = 2, ForAppending = 8
					f.writeline(endDate & "," & totalAsiTotal & "," & totalOasiTotal & "," & totalAspAsiTotal & "," & totalAspOasiTotal & "," & totalAssetTotal & "," & totalTaskAssetTotal & "," & totalPosAssetTotal & "," & totalAsiTotal360 & "," & totalAspAsiTotal360 & "," & totalTotalTotal & "," & totalGroupCodeTotal)
			end if ' cDate(logDate) <> endDate
			
			set f = nothing
			set fs = nothing
			
'		end if ' weekDay(date()) = 2 
		
		
		tempCompleteReportPage  = "<h1><strong>Embedded report has been disabled by administrator.</strong></h1><h3><a href='https://assess.connectiveleadership.com/admin/reports_db_activity_dev.asp?week=last&task=auto&emailSend=1'>Please go here to view the most recent database activity report.</a></h3>"
'		+++++	Assemble page to email
		autoEmailMessage1 = getBlockHtmlHead() & getBlockHtmlBanner() & tempCompleteReportPage & getBlockHtmlFooter()
		autoEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & completeReportPage & getBlockHtmlFooter()

'		autoEmailMessage = getBlockHtmlHead() & addFrame(getBlockHtmlOpenTable(emailTableWidth,"") & completeReportPage & getBlockHtmlCloseTable(),emailTableWidth,"#eeeeee",true) & getBlockHtmlFooter()
'		Response.Write ( autoEmailMessage )

'		+++++	Email copy of report to the site owner and admin
		
'		call sendEmail(application("mainEmail"), Application("adminEmail"),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
	if emailSend <> 1 then
		'call sendEmail(application("mainEmail"), Application("adminEmail"),autoEmailSubject,autoEmailMessage1,0) ' ssi/functions_formatting
		' temporarily disabled by MC on 2017-09-21 for deve purposes, emails now go to "tech@ email"
		' we shall restore functionality once weekly reports are working properly

		call sendEmail(application("mainEmail"), "tech@connectiveleadership.com",autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
		call sendEmail("tech@connectiveleadership.com", "tech@connectiveleadership.com",autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
	end if
		response.write(autoEmailMessage)
'		call sendEmail(jwEmail, jwEmail,autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'		call sendEmail(application("adminEmail"), Application("mainEmail2"),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting

		Response.Write("Activity report created") ' scheduled task run response message

		else ' display page in browser with extra report options 
			Response.Write(reportPageTitle & completeReportPage & getBlockCrLfHtml(colSpan))
			
			if Request.QueryString("type") <> "print" then ' display 'printer friendly' link
				Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & newDateFormHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())
%>
				<div align="center"><a href="<%=frameName%>.asp?type=print&amp;week=<%=urlWeek%>&amp;month=<%=urlMonth%>&amp;year=<%=urlYear%>"><img src="../images/system/icon_printer_friendly.gif" border="0"></a></div>
<%
			end if
	end if
	
	set rsDB = nothing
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