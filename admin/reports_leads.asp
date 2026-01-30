<%
'	Phase 8.0 10/12/2005 : rev1 3/26/2006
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

	autoCreate = false 'true ' for testing
	task = Request.QueryString("task")
	if task = "auto" then
		autoCreate = true
		else
			if not session("passAccess") then Response.Redirect("login.asp?task=logout")
	end if
	
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_leads.asp'-->

<%
'	+++++	Define page vars
	frameName = "reports_leads"
	tableWidth = 600
	colSpan = 2
	
	emailTableWidth = 600
	emailColSpan = 6
	
'	accountTypeLowerBound, accountTypeCount, accountTypeExclude set in ../ssi/functions_leads

	pageTitle = "All types of leads submitted in this week" ' on default entry
	basepageTitle = "<a href='reports.asp' class='linkHeading'>Reports:</a>&nbsp;"
	
'	+++++	Set default date range variables
'	Find current week (Sunday - Saturday) as default
	startDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+1)
	endDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+7)

	if Request.QueryString("week") = "last" then
		startDate = dateSerial(year(date()),month(date())-1,day(date())-weekday(date())+1+ ( (weekday(date())<=day(date())) * 7 ) ) ' placeholder; original logic retained below
		' keep original intent exactly:
		startDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+1-7)
		endDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+7-7)
		pageTitle = "All types of leads submitted in the last week"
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
		pageTitle = "All types of leads submitted"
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
	defaultSingleEmailSubject = "Your Honest-1 Auto leads summary"' & application("domainName")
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
		' *** FIXED VBScript bug here ***
		if IsNull(endMonth) or endMonth = "" then endMonth = 12
		endDay = checkNull(Request.Form("endDay"),"int")
		if isNull(endDay) or endDay = "" then endDay = 30
		endYear = checkNull(Request.Form("endYear"),"int")
		if isNull(endYear) or endYear = "" or endYear > 2100 then endYear = year(date())
		
		singleEmail = checkNull(Request.Form("singleEmail"),"memo")
		singleEmailSubject = checkNull(Request.Form("singleEmailSubject"),"memo")
		singleEmailBody = checkNull(Request.Form("singleEmailBody"),"memo")
		if isNull(singleEmailSubject) or singleEmailSubject = "" then singleEmailSubject = defaultSingleEmailSubject
		
		emailReport = checkNull(Request.Form("emailReport"),"t/f") ' functions_formatting

		pageTitle = "All types of leads submitted"
	end if ' newDates or emailReport
	
'	+++++	Set up date range
	startDate = dateSerial(startYear,startMonth,startDay)
	endDate = dateSerial(endYear,endMonth,endDay)
'	Response.Write("<br>startYear=" & startYear & " : startMonth=" & startMonth & " : monthsToUse=" & monthsToUse)
'	Response.Write("<br>startDate=" & startDate & " : endDate=" & endDate )

	set rsDB = Server.CreateObject("ADODB.Recordset")

	dim accountCount() ' used to count account types
	redim accountCount(accountTypeCount+3) ' accountTypeCount set in functions_leads.asp
	for c = 1 to accountTypeCount+3
		accountCount(c) = 0
	next
		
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
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 100px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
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
'	reportPageTitle =					"<tr class='heading1'>" & chr(10)
'	reportPageTitle = reportPageTitle & "  <td height='25' colspan='" & emailColSpan-1 & "'>" & basePageTitle & pageTitle & "</td>" & chr(10)
'	reportPageTitle = reportPageTitle & "  <td align='right'>" & pageIconHtml & "</td>" & chr(10)
'	reportPageTitle = reportPageTitle & "</tr>" & chr(10)
'	reportPageTitle = getBlockHtmlOpenTable(emailTableWidth,"") & reportPageTitle & getBlockHtmlCloseTable()' & "&nbsp;"
	reportPageTitle =					"<tr class='heading1'>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td colspan='" & emailColSpan-1 & "' width='" & tableWidth-20 & "'><img src='" & getServerImageUrl() & "images/spacer.gif' width='" & tableWidth-20 & "' height='1'></td>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td width='20'><img src='" & getServerImageUrl() & "images/spacer.gif' width='20' height='1'></td>" & chr(10)
	reportPageTitle = reportPageTitle & "</tr><tr class='heading1'>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td height='24' colspan='" & emailColSpan-1 & "'>" & basePageTitle & pageTitle & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td align='right'>" & pageIconHtml & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "</tr>" & chr(10)
	reportPageTitle = getBlockHtmlOpenTable(emailTableWidth,"") & reportPageTitle & getBlockHtmlCloseTable()' & "&nbsp;"
			
	autoEmailSubject = "Your H1 " & pageTitle & " report"
'	autoEmailSubject = " leads from " & companyName & " from " & startDate & " to " & endDate' Application("companyName") & 
	
	dateRangeHtml =	" between " & weekdayName(weekday(startDate)) & " " & monthName(month(startDate)) & " " & day(startDate) & ", " & year(startDate)
	dateRangeHtml = dateRangeHtml & " and " & weekdayName(weekday(endDate)) & " " & monthName(month(endDate)) & " " & day(endDate) & ", " & year(endDate)

	completeReportPage = "" ' reset.  Will contain all report data in html form
	block1Data = "" ' Lead accounts
	block2Data = "" ' Data capture forms used
	block3Data = "" ' Not used
	
'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block1Data, leads list	
	SQL = "SELECT a.ID, a.activeRecord, a.accountType, a.dateAdded, a.firstName, a.lastName, a.email, ai.billCity, ai.billState, ai.phoneNum, ai.workPhone " & _
	      "FROM (records.accountInfo ai LEFT JOIN records.account a ON ai.ID = a.ID) " & _
	      "WHERE (a.accountType>=" & accountTypeLowerBound & " AND a.accountType<>" & accountTypeExclude & " AND a.accountType<>" & accountTypeExclude2 & ") " & _
	      "AND (a.dateAdded>='" & formatDate(startDate) & "' AND a.dateAdded<='" & formatDate(endDate) & "')" & _
	      " ORDER BY a.dateAdded DESC"

	rCount = 0
	rowFormat = "tableFont"	
	rsDB.CursorLocation = 3
	rsDB.Open SQL, recordsConn, 0,1
	if not rsDB.BOF and not rsDB.eof then ' records found
		block1Data =			  "<tr><td colspan='" & emailColSpan & "' width='100%'></td></tr>" & chr(10)
		block1Data = block1Data & "<tr class='tableHeading2'>" & chr(10)
		block1Data = block1Data & "  <td align='center' valign='bottom' height='18'>Date</td>" & chr(10)
		block1Data = block1Data & "  <td align='left' valign='bottom'>&nbsp;Name</td>" & chr(10)
		block1Data = block1Data & "  <td align='left' valign='bottom'>&nbsp;Account type</td>" & chr(10)
		block1Data = block1Data & "  <td align='center' valign='bottom'>City / State</td>" & chr(10)
		block1Data = block1Data & "  <td align='center' valign='bottom'>Phone #</td>" & chr(10)
		block1Data = block1Data & "  <td align='left' valign='bottom'>&nbsp;</td>" & chr(10)
		block1Data = block1Data & "</tr>" & chr(10)

		do while not rsDB.EOF
			dateAdded = rsDB("dateAdded")
			ID = rsDB("ID")
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			if isNull(firstName) and isNull(lastName) then firstName = "No name on file"
			fullName = firstName & "&nbsp;" & lastName
			if sortBy = "lastName" then
				fullName = lastName & ", " & firstName
			end if
			if len(fullName) > 38 then fullName = left(fullName,37) & ".."
			if not CBool(rsDB("activeRecord")) then fullName = "<strike>" & fullName & "</strike>"
			fullNameLink = fullName
'			fullNameLink = "<a href='follow_up_edit.asp?ID=" & ID  & "' class='tableLink'>" & fullName & "</a>&nbsp;"
			
			accountType = rsDB("accountType")
			
			if accountType = "" then accountType = accountTypeCount+1 ' blank value
			if accountType < accountTypeLowerBound or accountType > accountTypeCount then accountType = accountTypeCount+3 ' Out of range
			if isNull(accountType) then accountType = accountTypeCount+2 ' Nulls
			accountTypeHtml = getAccountTypeText(accountType) ' functions_extras
			accountTypeLink = accountTypeHtml
			
			if session("passAccess") or autoCreate then
				absoluteURL = "" ' full url if needed
				if session("onWeb") then absoluteURL = "https://" & application("domainName") & "/admin/"
	
				fullNameLink = "<a href='" & absoluteURL & "follow_up_edit.asp?ID=" & ID & "' class='tableLink'>" & fullName & "</a>&nbsp;"
				accountTypeLink = "<a href='" & absoluteURL & "leads.asp?search=yes&searchFilter=" & accountType & "' class='tableLink'>" & accountTypeHtml & "</a>"
			end if
			
			accountCount(accountType) = accountCount(accountType) + 1 ' counter
				
			billCity = addSpace(rsDB("billCity")) ' ../ssi/functions_record_display - &nbsp;
			billState = rsDB("billState")
			if not isNull(billState) then billCity = billCity & ", " & left(billState,2)
							
			phoneNum = addSpace(rsDB("phoneNum"))
			if phoneNum = "&nbsp;" then phoneNum = addSpace(rsDB("workPhone"))

			emailLinkIcon = addSpace(rsDB("email"))
			if emailLinkIcon <> "&nbsp;" then emailLinkIcon = "<a href='mailto:" & emailLinkIcon & "?subject=" & Application("companyName") & "'><img src='" & getServerImageUrl() & "images/system/icon_envelope.gif' border='0'></a>"
				
			block1Data = block1Data & "<tr class='" & rowFormat & "'>" & chr(10)
			block1Data = block1Data & "  <td align='right' height='22'>" & setDate(dateAdded) & "</td>" & chr(10)
			block1Data = block1Data & "  <td align='left'>&nbsp;" & fullNameLink & "</td>" & chr(10)
			block1Data = block1Data & "  <td align='left'>&nbsp;" & accountTypeLink & "</td>" & chr(10)
			block1Data = block1Data & "  <td align='right'>" & billCity & "&nbsp;</td>" & chr(10)
			block1Data = block1Data & "  <td align='right' width='110'>" & phoneNum & "&nbsp;</td>" & chr(10)
			block1Data = block1Data & "  <td align='center'>" & emailLinkIcon & "</td>" & chr(10)
			block1Data = block1Data & "</tr>" & chr(10)
				
			if rowFormat = "tableFont" then
				rowFormat = "tableFont2"
				else
					rowFormat = "tableFont"
			end if	

			rsDB.MoveNext
			rCount = rCount + 1
	'		if rCount > 19 then exit do
		loop
		
		block1Data = block1Data & "<tr class='tableHeading2'>" & chr(10)
		block1Data = block1Data & "  <td colspan='" & emailColSpan & "'>Total number of leads: " & rCount & "</td>" & chr(10)
		block1Data = block1Data & "</tr>" & chr(10)
	
		else ' no records found
			block1Data = ""			
	end if ' records found
	rsDB.Close
	
'	Prepare block1
	block1Heading =					"<tr class='fontHeading'>" & chr(10)
	block1Heading = block1Heading & "  <td valign='bottom' colspan='" & emailColSpan-1 & "'><b>" & pageTitle & "</b></td>" & chr(10)
	block1Heading = block1Heading & "  <td>&nbsp;</td>" & chr(10)
	block1Heading = block1Heading & "</tr>" & chr(10)
	
	block1Heading = block1Heading & "<tr>" & chr(10)
	block1Heading = block1Heading & "  <td height='22' colspan='" & emailColSpan & "'>"
	block1Heading = block1Heading & formatS(rCount,"lead was","leads were") & " submitted " & dateRangeHtml
	block1Heading = block1Heading & "  </td></tr>" & chr(10)
'	Assemble block1 table
	block1Data = getBlockHtmlOpenTable(emailTableWidth,"") & block1Heading & block1Data & getBlockHtmlCloseTable()' & "&nbsp;"


'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block2Data, Data capture forms used
	
	rowFormat = "tableFont"
	accountTypeCountMax = accountTypeCount ' do not display blank,null and out of range info
	if session("webMasterAccess") or autoCreate then accountTypeCountMax = accountTypeCount + 3
	for c = accountTypeLowerBound to accountTypeCountMax
		if c <> accountTypeExclude and c <> accountTypeExclude2 then ' exclude an accountType
			block2Data = block2Data & "<tr class='" & rowFormat & "'>" & chr(10)
			block2Data = block2Data & "  <td colspan='" & emailColSpan & "' height='20'>" & getAccountTypeText(c) & ": " & accountCount(c) & "</td>" & chr(10)
			block2Data = block2Data & "</tr>" & chr(10)
		end if
		
		if rowFormat = "tableFont" then
			rowFormat = "tableFont2"
			else
				rowFormat = "tableFont"
		end if	
	next
		
	block2Data = block2Data & "<tr class='tableHeading2'>" & chr(10)
	block2Data = block2Data & "  <td colspan='" & emailColSpan & "'>Total submissions: " & rCount & "</td>" & chr(10)
	block2Data = block2Data & "</tr>" & chr(10)
	
'	Prepare block2
	block2Heading =					"<tr class='heading2'>" & chr(10)
	block2Heading = block2Heading & "  <td valign='bottom' colspan='" & emailColSpan-1 & "'>Data capture forms used</td>" & chr(10)
	block2Heading = block2Heading & "  <td'>&nbsp;</td>" & chr(10)
	block2Heading = block2Heading & "</tr>" & chr(10)
'	Assemble block2 table	
	block2Data = getBlockHtmlOpenTable(emailTableWidth,"") & block2Heading & block2Data & getBlockHtmlCloseTable()' & "&nbsp;"
	if rCount = 0 then block2Data = ""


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
'	newDateFormHtml = newDateFormHtml & getBlockCrLfHtml(colSpan)
	
'	+++++	Create email report to an address form html for admin page
	emailFormHtml = makeEmailFormHtml(ID,frameName,emailColSpan,singleEmail,singleEmailSubject,singleEmailBody) ' functions_formatting

'	+++++++++++++++++++++++++++++
'	+++++	Create html for all pages
	completeReportPage = block1Data & block2Data & block3Data
	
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
	
	if autoCreate then ' do scheduled task - Auto email report to adminEmail
'		+++++	Assemble page to email
		autoEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & completeReportPage & getBlockHtmlFooter()
'		autoEmailMessage = getBlockHtmlHead() & addFrame(getBlockHtmlOpenTable(emailTableWidth,"") & completeReportPage & getBlockHtmlCloseTable(),emailTableWidth,"#eeeeee",true) & getBlockHtmlFooter()
'		Response.Write ( autoEmailMessage )

'		+++++	Email copy of report to the site owner and admin
		call sendEmail(application("mainEmail"), Application("mainEmail"),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'		call sendEmail(application("adminEmail"), Application("mainEmail2"),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
		
		Response.Write("Lead submission report created") ' scheduled task run response message
		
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
