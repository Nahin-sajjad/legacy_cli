<!--#include virtual='/ssi/functions_formatting.asp'-->
<%
'	ver 7.0 4/12/6, 2/10/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	<!--#include virtual='/ssi/functions_extras.asp'-->

'	Functions & subs
'	currencyTest()
'	setDate()
'	setDateV2()
'	time24()
'	convertTF_to_01
'	addSpace()
'	displayMsg()
'	displayValidationMsg()
'	getCountryName()
'	IsEven()
'	showLearnedAbout()
'	showSeminarTypes()
'	showOption()
'	showStates() ' 2/10/2007
'	showCountries()
'	showCountriesV2()
'	showTitles() ' 2/27/2015
'	getAccountName()
'	getComments()
'	getAccountNotes()
'	findImageName()
'	accountTypes()
'	getAccountTypeText()
'	getShipMethodHtml()
'	getColorDropDownHtml()

'	getGroupCodefromMemberID()
'	getMemberIDfromGroupCode()
'	getOrderType()

'	getAdminName()
'	getGroupName()

'	getEvaluatorCount(subGroupCode,subSex)
'   getPeriodEvaluatorCount(startDate,endDate)
'	getAspEvaluatorCount(subGroupCode,subSex)
'   getPeriodAspEvaluatorCount(startDate,endDate)

'	fnGraphColor()

'	validateEmail(email)
'	GenerateRandomString(min, max)
'	Get360Count
'	RegExStr()
'	graphLinkHtml
'	Escape()
'	languageGetText()
'	date2epoch
'	getRCGroupList
'	checkJobStatus()

	function currencyTest(theAmount)
		if isNumeric(theAmount) then
			currencyTest = formatCurrency(theAmount,2,-1,0,-1)
			else
				currencyTest = "N/A"
		end if
	end function

	function currencyTestV2(theAmount)
		currencyTestV2 = formatCurrency(theAmount,2,-1,0,-1)
	end function

	function setDate(theDate)' 10/10/2001
		if isDate(theDate) then ' turn 7/26/2001 into 7/26/01
			setDate = month(theDate) & "/" & day(theDate) & "/" & right(theDate,2)
			else
				setDate = "&nbsp;"
		end if
	end function

	function setDateV2(theDate)' 1/11/2017
		if isDate(theDate) then ' turn 2017-01-26 into 1/26/2017
			setDateV2 = FormatDateTime(theDate,vbShortDate)
			else
				setDateV2 = "&nbsp;"
		end if
	end function

	function time24(theTime)
		time24 = FormatDateTime(theTime,vbshorttime)
		secs = Second(theTime)
		time24 = time24 & ":" & secs
	end function

	function setDateTimeForTSQL()' 2/14/2017
 		' the purpose of this function is to turn ASP 'Now()' date/time function
 		' from 2/14/2017 1:56:34 PM to 2/14/2017 13:56:34 for proper storage into t-SQL database as Date(2) field type
 		currentNowVariable = Now()
		setDateTimeForTSQL = FormatDateTime(currentNowVariable,vbShortDate) & " " & time24(currentNowVariable)
	end function

	function addSpace(theField)
		if isNull(theField) then theField = "&nbsp;"
		addSpace = theField
	end function

	function displayMsg(msgText) ' 11/12/2006
		if msgText <> "" then
			iconHtml = "<img src='../images/system/icon_check.gif'>"
			if inStr(lcase(msgText),"error") or inStr(lcase(msgText),"no actions") or inStr(lcase(msgText),"please enter") or inStr(lcase(msgText),"no account") or inStr(lcase(msgText),"please tell") or inStr(lcase(msgText),"not be found") or inStr(lcase(msgText),"not valid") then iconHtml = "<img src='../images/system/icon_ex.gif' align=''>"

			Response.Write("<tr>" & chr(10))
			Response.Write("	<td class='formField' colspan='" & colSpan & "' align='center'>" & iconHtml & "&nbsp;" & msgText & "</td>" & chr(10))
			Response.Write("</tr>" & chr(10))
		end if
	end function

	function displayMsgV2(msgText) ' 11/12/2006
		if msgText <> "" then
			iconHtml = "<img src='../images/system/icon_check.gif'>"
			if inStr(lcase(msgText),"error") or inStr(lcase(msgText),"no actions") or inStr(lcase(msgText),"please enter") or inStr(lcase(msgText),"no account") or inStr(lcase(msgText),"please tell") or inStr(lcase(msgText),"not be found") or inStr(lcase(msgText),"not valid") then iconHtml = "<img src='../images/system/icon_ex.gif' align=''>"

			Response.Write("<tr>" & chr(10))
			Response.Write("	<td class='formField' colspan='" & colSpan & "' align='center'>")
			Response.Write("<div style='margin-top:10px;margin-bottom:20px; padding:10px; border:2px solid #000'>")
			Response.Write("	" & iconHtml & "&nbsp;" & msgText & "</td>" & chr(10))
			Response.Write("	</td>" & chr(10))
			Response.Write("</tr>" & chr(10))
		end if
	end function

	function displayMsgBootstrap(msgText,alertType) ' 06/29/2016
		if msgText <> "" then
			Response.Write("<div class='alert alert-" & alertType & "' role='alert' style='margin-top:10px;'>" & chr(10))
			Response.Write("<a href='#' class='close' data-dismiss='alert' aria-label='close>&times;</a>" & chr(10))
			Response.Write(msgText)
			Response.Write("</div>" & chr(10))
		end if
	end function

	sub displayValidationMsgArray(msgCode,singleMessage)'	1/13/2005
		dim msgCodeArr
		if mid(msgCode,1,1)="," then msgCode=mid(msgCode,2)
		msgCodeArr = split(msgCode,",")

		if msgCode <> "" then
			Response.Write("  <tr>" & chr(10))
			Response.Write("	<td class='formField' colspan='" & colSpan & "' align='center' valign='top'><img src='../images/system/icon_ex.gif'>&nbsp;<font color='#990000'><b>More information is required</b></font>")

			if singleMessage then
				for each msg in msgCodeArr
					if isNumeric(msg) then
						Response.write("<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<b>" & msgText(msg) & "</b>")
					end if
					exit for
				next
			else
				for each msg in msgCodeArr
					if isNumeric(msg) then
						Response.write( "<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<b>" & msgText(msg) & "</b>")
					end if
				next
			end if
			Response.Write("<br>&nbsp;</td></tr>" & chr(10))
		end if
	end sub

	sub displayValidationMsg(msgCode,singleMessage)'	1/13/2005
		if msgCode <> "" and isNumeric(msgCode) then
			Response.Write("  <tr>" & chr(10))
			Response.Write("	<td class='formField' colspan='" & colSpan & "' align='center' valign='top'><img src='../images/system/icon_ex.gif'>&nbsp;<font color='#990000'><b>More information is required</b></font>")

			if singleMessage then
				Response.write("<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<b>" & msgText(msgCode) & "</b>")
				else
			for c = len(msgCode) to 1 step -1
				Response.write( "<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<b>" & msgText(cInt(mid(msgCode,c,1))) & "</b>")
			next
			end if
			Response.Write("<br>&nbsp;</td></tr>" & chr(10))
		end if
	end sub

	sub displayValidationMsgNoErrors(msgCode,singleMessage)'	1/13/2005
		if msgCode <> "" and isNumeric(msgCode) then
			Response.Write("  <tr>" & chr(10))
			Response.Write("	<td class='formField' colspan='" & colSpan & "' align='center' valign='top'>")

			if singleMessage then
				Response.write("<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<b>" & msgText(msgCode) & "</b>")
				else
			for c = len(msgCode) to 1 step -1
				Response.write( "<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<b>" & msgText(cInt(mid(msgCode,c,1))) & "</b>")
			next
			end if
			Response.Write("<br>&nbsp;</td></tr>" & chr(10))
		end if
	end sub

	sub displayValidationMsgBootstrap(msgCode,singleMessage)'	8/9/2017 MC
		if msgCode <> "" and isNumeric(msgCode) then
			Response.write("<div class='alert alert-danger alert-dismissable fade in'>")
			Response.write("<a href='#'' class='close' data-dismiss='alert' aria-label='close'>x</a>")
			Response.write( "<strong>More information is required</strong><br>")

			if singleMessage then
				Response.write( msgText(msgCode) )
				else
			for c = len(msgCode) to 1 step -1
				Response.write( "<p>" & msgText(cInt(mid(msgCode,c,1))) )
			next
			end if
			Response.Write("</div>")
		end if
	end sub

	sub displayValidationMsgNoErrorsBootstrap(msgCode,singleMessage)'	8/9/2017 MC
		if msgCode <> "" and isNumeric(msgCode) then
			Response.write("<div class='alert alert-success alert-dismissable fade in'>")
			Response.write("<a href='#'' class='close' data-dismiss='alert' aria-label='close'>x</a>")

			if singleMessage then
				Response.write( msgText(msgCode) )
				else
			for c = len(msgCode) to 1 step -1
				Response.write( "<p>" & msgText(cInt(mid(msgCode,c,1))) )
			next
			end if
			Response.Write("</div>")
		end if
	end sub

	function getCountryName(countryCode)
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getCountryName = ""' default
		if isNumeric(countryCode) and countryCode <> "" then
			rsDBfunction.open "SELECT countries.country FROM records.countries WHERE countryCode=" & countryCode,recordsConn,0,1
			if not rsDBfunction.eof then getCountryName = rsDBfunction("country")
			rsDBfunction.close
		end if
		set rsDBfunction = nothing
	end function

	function showLearnedAbout( selectedIndex , ID)
		if isNull(selectedIndex) or selectedIndex = "" then selectedIndex = 0
		dim howLearnedAbout(18) ' also update on admin/reports_how_learned.asp
		howLearnedAbout(0) = "" ' Unknown on reports page, blank on ssi/
		howLearnedAbout(1) = "Other"
		howLearnedAbout(2) = "Web search engine"
		howLearnedAbout(3) = "Friend or relative"
		howLearnedAbout(4) = "Yahoo"
		howLearnedAbout(5) = "Google"
		howLearnedAbout(6) = "AOL"

	'	howLearnedAbout(7) = "Power Marketing" ' these items (7-10) match H1 items
	'	howLearnedAbout(8) = "AutoCentersForSale.com"
	'	howLearnedAbout(9) = "Yellow Pages"
	'	howLearnedAbout(10) = "Coupon / Ad"

	'	howLearnedAbout(11) = "Entrepreneur Magazine"
	'	howLearnedAbout(12) = "Fortune Magazine"
	'	howLearnedAbout(13) = "Car and Driver"

	'	howLearnedAbout(14) = "Honest-1.com" ' 5/10/6
		howLearnedAbout(15) = "MSN" ' 5/10/6
		howLearnedAbout(16) = "Netscape" ' 5/10/6

        if isNull(selectedIndex) then selectedIndex = ""
        if selectedIndex = "getOption" then ' return the referrer method
            if ID = "" or not isNumeric(ID) then ID = 0
            showLearnedAbout = howLearnedAbout(ID)
            else ' display information
				if selectedIndex = "" or not isNumeric(selectedIndex) then selectedIndex = 0
                if ID = "0" or selectedIndex = "0" or session("webMasterAccess") then ' new record, unknown, or 'select' chosen - allow to be set ' webmaster can always update
'                   display drop down menu
					Response.Write("<select class='editFormSelectFieldFormat' name='howLearnedAbout'>" & chr(10))
					Response.Write("<option value=''> - Select a referrer</option>" & chr(10))

					if session("passAccess") then
						Response.Write("<option value='0'")
						if selectedIndex = "0" then Response.Write(" selected")
						Response.Write(">Unknown</option>" & chr(10))
					end if

			'		call showOption(8,howLearnedAbout(8),selectedIndex)' acfs.com
			'		call showOption(14,howLearnedAbout(14),selectedIndex)' h1.com
					call showOption(4,howLearnedAbout(4),selectedIndex)
					call showOption(5,howLearnedAbout(5),selectedIndex)
					call showOption(6,howLearnedAbout(6),selectedIndex)
					call showOption(15,howLearnedAbout(15),selectedIndex)
					call showOption(16,howLearnedAbout(16),selectedIndex)
					call showOption(2,howLearnedAbout(2),selectedIndex)
					call showOption(3,howLearnedAbout(3),selectedIndex)
					call showOption(1,howLearnedAbout(1),selectedIndex)
	'				call showOption(7,howLearnedAbout(7),selectedIndex)' power marketing
	'				call showOption(9,howLearnedAbout(9),selectedIndex)' yellow pages
	'				call showOption(10,howLearnedAbout(10),selectedIndex)' coupon ad
			'		call showOption(11,howLearnedAbout(11),selectedIndex) ' Entrepreneur Magazine
			'		call showOption(12,howLearnedAbout(12),selectedIndex) ' Fortune Magazine
			'		call showOption(13,howLearnedAbout(13),selectedIndex) ' Car and Driver

					Response.Write("</select>" & chr(10))
					else' display howLearnedAbout method only - do not allow edit
						Response.Write("<input type='hidden' name='howLearnedAbout' value='" & selectedIndex & "'>")
						Response.Write(howLearnedAbout(selectedIndex))
				end if
		end if
	end function

	function showSeminarTypes( selectedIndex , ID)
		if isNull(selectedIndex) or selectedIndex = "" then selectedIndex = 0
		dim seminarType(8) ' also update on admin/reports_how_learned.asp
		seminarType(0) = "" ' Unknown on reports page, blank on ssi/
		seminarType(1) = "CTS"
		seminarType(2) = "ATS"
		seminarType(3) = "APU_Fall_2015 "
		seminarType(4) = "CTS_2016_Jan "
		seminarType(5) = "ATS_2016_Jan "
		seminarType(6) = "APU_Spring_2016_CTS "
		seminarType(7) = "CTS_Aug_2016 "
		seminarType(8) = "ATS_Aug_2016 "

        if isNull(selectedIndex) then selectedIndex = ""
        if selectedIndex = "getOption" then ' return the referrer method
            if ID = "" or not isNumeric(ID) then ID = 0
            showSeminarTypes = seminarType(ID)
            else ' display information
				if selectedIndex = "" or not isNumeric(selectedIndex) then selectedIndex = 0
'                if ID = "0" or selectedIndex = "0" or session("webMasterAccess") then ' new record, unknown, or 'select' chosen - allow to be set ' webmaster can always update
'                   display drop down menu
				Response.Write("<select class='editFormSelectFieldFormat' name='seminarType'>" & chr(10))
				Response.Write("<option value=''>no access</option>" & chr(10))

				call showOption(1,seminarType(1),selectedIndex)
				call showOption(2,seminarType(2),selectedIndex)
				call showOption(3,seminarType(3),selectedIndex)
				call showOption(4,seminarType(4),selectedIndex)
				call showOption(5,seminarType(5),selectedIndex)
				call showOption(6,seminarType(6),selectedIndex)
				call showOption(7,seminarType(7),selectedIndex)
				call showOption(8,seminarType(8),selectedIndex)

				Response.Write("</select>" & chr(10))
'					else' display howLearnedAbout method only - do not allow edit
'						Response.Write("<input type='hidden' name='seminarType' value='" & selectedIndex & "'>")
'						Response.Write(seminarType(selectedIndex))
'				end if
		end if
	end function

	sub showOption(optionID,optionText,aboutIndex) ' used by showLearnedAbout(,) sub.
		if isNull(aboutIndex) then aboutIndex = ""
		Response.Write("<option value='" & optionID & "'")
		if cStr(aboutIndex) = cStr(optionID) then Response.Write(" selected")
		Response.Write(">" & optionText & "</option>" & chr(10))
	end sub

	sub showStates(subFieldName, subValue) ' 2/10/2007
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		if isNull(subValue) then subValue = ""
		subValue = lCase(subValue)
		if not application("shipInternational") then ' USA only, use a drop down menu for the state field
			Response.Write("<select class='editFormSelectFieldFormat' name='" & subFieldName & "'>" & chr(10))
			Response.Write("<option value=''>- Select a state</option>" & chr(10))

			SQL = "SELECT states.stateName, states.stateAbbr FROM records.states ORDER BY stateName"
			rsDBfunction.open SQL, recordsConn, 0, 1
			while not rsDBfunction.eof
				subState = rsDBfunction("stateName")
				subStateAbbr = rsDBfunction("stateAbbr")

	'			Response.Write("<option value='" & subState & "'")' full name to be saved in db
				Response.Write("<option value='" & subStateAbbr & "'")' state abbreviation to be saved in db
				if subValue = lCase(subState) or subValue = lCase(subStateAbbr) then Response.Write(" selected")
				Response.Write(">" & subState & "</option>" & chr(10))

				rsDBfunction.movenext
			wend
			rsDBfunction.close
			Response.Write("</select>" & chr(10))

		else ' ship international, use a write in field for the state
			Response.Write("<input type='text' class='editFormTextFormat' size='30' maxlength='30' name='" & subFieldName & "' value='" & subValue & "'>" & chr(10))
		end if

		set rsDBfunction = nothing
	end sub

	sub showStatesV2(subFieldName, subValue) ' 2/26/2017
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		if isNull(subValue) then subValue = ""
		subValue = lCase(subValue)
		Response.Write("<select class='editFormSelectFieldFormat' name='" & subFieldName & "' id='" & subFieldName & "Select'>" & chr(10))
		Response.Write("<option value=''>- Select a state</option>" & chr(10))

		SQL = "SELECT states.stateName, states.stateAbbr FROM records.states ORDER BY stateName"
		rsDBfunction.open SQL, recordsConn, 0, 1
		while not rsDBfunction.eof
			subState = rsDBfunction("stateName")
			subStateAbbr = rsDBfunction("stateAbbr")

'			Response.Write("<option value='" & subState & "'")' full name to be saved in db
			Response.Write("<option value='" & subStateAbbr & "'")' state abbreviation to be saved in db
			if subValue = lCase(subState) or subValue = lCase(subStateAbbr) then Response.Write(" selected")
			Response.Write(">" & subState & "</option>" & chr(10))

			rsDBfunction.movenext
		wend
		rsDBfunction.close
		Response.Write("</select>" & chr(10))

		set rsDBfunction = nothing
	end sub


	sub showCountries(subFieldName, subValue) ' 1/16/2006
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
	'	if isNull(subValue) then subValue = ""
		if isNull(subValue) then subValue = application("domesticShipCode")
		subValue = lCase(subValue)

		if application("shipInternational") then ' show country drop down menu
			Response.Write("<select class='editFormSelectFieldFormat' name='" & subFieldName & "'>" & chr(10))
			Response.Write("<option value=''>- Select a country</option>" & chr(10))
			Response.Write("<option value='840'>United States of America</option>" & chr(10))

			SQL = "SELECT countries.countryCode, countries.country FROM records.countries ORDER BY country"
		'	rsDB.Open "SELECT countries.countryCode, countries.country FROM countries ORDER BY country;", recordsConn, 0, 1
			rsDBfunction.open SQL, recordsConn, 0, 1
			while not rsDBfunction.eof
				subCountry = rsDBfunction("country")
				subCountryCode = rsDBfunction("countryCode")

	'			Response.Write("<option value='" & subCountry & "'")' full name to be saved in db
				Response.Write("<option value='" & subCountryCode & "'") ' Country code to be saved in db
				if subValue = lCase(subCountryCode) then Response.Write(" selected")
				Response.Write(">" & subCountry & "</option>" & chr(10))

				rsDBfunction.movenext
			wend
			rsDBfunction.close
			Response.Write("</select>" & chr(10))
			set rsDBfunction = nothing

			else ' show default domestic country - do not allow select
				Response.Write( getCountryName(application("domesticShipCode")) & "<input type='hidden' name='" & subFieldName & "' value='" & application("domesticShipCode") & "'></td>")' USA
		end if
	end sub

	sub showCountriesV2(subFieldName, subValue, subClass) ' 1/16/2006
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
	'	if isNull(subValue) then subValue = ""
		if isNull(subValue) then subValue = application("domesticShipCode")
		subValue = lCase(subValue)
		subID = "billCountryInputID"
		if application("shipInternational") then ' show country drop down menu
			Response.Write("<select class='editFormSelectFieldFormat " & subClass & "' id='" & subID & "' name='" & subFieldName & "'>" & chr(10))
			Response.Write("<option value=''>- Select a country</option>" & chr(10))
			Response.Write("<option value='840'>United States of America</option>" & chr(10))

			SQL = "SELECT countries.countryCode, countries.country FROM records.countries ORDER BY country"
		'	rsDB.Open "SELECT countries.countryCode, countries.country FROM countries ORDER BY country;", recordsConn, 0, 1
			rsDBfunction.open SQL, recordsConn, 0, 1
			while not rsDBfunction.eof
				subCountry = rsDBfunction("country")
				subCountryCode = rsDBfunction("countryCode")

	'			Response.Write("<option value='" & subCountry & "'")' full name to be saved in db
				Response.Write("<option value='" & subCountryCode & "'") ' Country code to be saved in db
				if subValue = lCase(subCountryCode) then Response.Write(" selected")
				Response.Write(">" & subCountry & "</option>" & chr(10))

				rsDBfunction.movenext
			wend
			rsDBfunction.close
			Response.Write("</select>" & chr(10))
			set rsDBfunction = nothing

		end if
	end sub

	sub showCountriesResponsive(subFieldName, subValue) ' 1/16/2006
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
	'	if isNull(subValue) then subValue = ""
		if isNull(subValue) then subValue = application("domesticShipCode")
		subValue = lCase(subValue)

		'if application("shipInternational") then ' show country drop down menu
			Response.Write("<select class='form-control c-select' name='" & subFieldName & "' id='" & subFieldName & "'>" & chr(10))
			Response.Write("<option value=''>- Select a country</option>" & chr(10))
			Response.Write("<option value='840'>United States of America</option>" & chr(10))

			SQL = "SELECT countryCode, country FROM records.countries ORDER BY country"
		'	rsDB.Open "SELECT countries.countryCode, countries.country FROM countries ORDER BY country;", recordsConn, 0, 1
			rsDBfunction.open SQL, recordsConn, 0, 1
			while not rsDBfunction.eof
				subCountry = rsDBfunction("country")
				subCountryCode = rsDBfunction("countryCode")

	'			Response.Write("<option value='" & subCountry & "'")' full name to be saved in db
				Response.Write("<option value='" & subCountryCode & "'") ' Country code to be saved in db
				if subValue = lCase(subCountryCode) then Response.Write(" selected")
				Response.Write(">" & subCountry & "</option>" & chr(10))

				rsDBfunction.movenext
			wend
			rsDBfunction.close
			Response.Write("</select>" & chr(10))
			set rsDBfunction = nothing

			'else ' show default domestic country - do not allow select
				'Response.Write( getCountryName(application("domesticShipCode")) & "<input type='hidden' name='" & subFieldName & "' value='" & application("domesticShipCode") & "'></td>")' USA
		'end if
	end sub


	sub showTitles(subFieldName, subValue) ' 1/16/2006
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		Response.Write("<select class='editFormSelectFieldFormat' name='" & subFieldName & "'>" & chr(10))
		Response.Write("<option value=''>- Select a title</option>" & chr(10))

		SQL = "SELECT titles.title FROM titles ORDER BY title"
		rsDBfunction.open SQL, recordsConn, 0, 1
		while not rsDBfunction.eof
			subTitle = rsDBfunction("title")
			subID = rsDBfunction("titleID")

			Response.Write("<option value='" & titleID & "'")
			if subValue = subID then Response.Write(" selected")
			Response.Write(">" & subTitle & "</option>" & chr(10))

			rsDBfunction.movenext
		wend
		rsDBfunction.close
		Response.Write("</select>" & chr(10))
		set rsDBfunction = nothing

	end sub

	function getTitle(titleID,subTitle) ' values: ID, menu
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getTitle = ""
		if isNull(titleID) or titleID = "" or not isNumeric(titleID) then titleID = 0

		select case subTitle
			case "menu" ' make drop down menu html
				rsDBfunction.Open "SELECT titles.titleID, titles.title FROM titles ORDER BY title", recordsConn, 0,1

				if not rsDBfunction.BOF and not rsDBfunction.EOF then

					getTitle = getTitle & "<select class='editFormSelectFieldFormat' name='titleID'>" & chr(10)
					getTitle = getTitle & "<option value=''>- Select a title</option>" & chr(10)

					while not rsDBfunction.eof
						getTitle = getTitle & "<option value='" & rsDBfunction("orderTypeID") & "'"
						if titleID = rsDBfunction("orderTypeID") then getOrderType = getOrderType & " selected"
						getOrderType = getOrderType & ">" & rsDBfunction("orderType") & "</option>" & chr(10)
						rsDBfunction.movenext
					wend
					getOrderType = getOrderType & "</select>" & chr(10)
				end if
				rsDBfunction.Close

			case else ' return name
				rsDBfunction.Open "SELECT orderTypes.orderType FROM orderTypes WHERE orderTypeID=" & subID, recordsConn, 0,1
				if not rsDBfunction.BOF and not rsDBfunction.EOF then getOrderType = rsDBfunction("orderType")
				rsDBfunction.Close

		end select

		if isNull(getOrderType) then getOrderType = ""
	end function

	function getAccountName(accountID) ' 1/30/6
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getAccountName = ""
		if accountID <> "" and isNumeric(accountID) then
			rsDBfunction.Open "SELECT account.firstName, account.lastName FROM records.account WHERE ID=" & accountID, recordsConn, 1,1
			if not rsDBfunction.BOF and not rsDBfunction.EOF then getAccountName = rsDBfunction("firstName") & " " & rsDBfunction("lastName")
			if isNull(getAccountName) then getAccountName = ""
			if getAccountName = " " then getAccountName = ""
			rsDBfunction.Close
		end if
		set rsDBfunction = nothing
	end function

	function getAccountNameText(accountID) ' 11/14/6
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getAccountNameText = ""
		if accountID <> "" and isNumeric(accountID) then
			rsDBfunction.Open "SELECT account.activeRecord, account.firstName, account.lastName FROM account WHERE ID=" & accountID, recordsConn, 0,1
			if not rsDBfunction.BOF and not rsDBfunction.EOF then getAccountNameText = rsDBfunction("firstName") & " " & rsDBfunction("lastName")
			if isNull(getAccountNameText) then getAccountNameText = ""
			if getAccountNameText = " " then getAccountNameText = ""
			if getAccountNameText = "" then getAccountNameText = "No name on file"
			if not CBool(rsDBfunction("activeRecord")) then getAccountNameText = "<strike>" & getAccountNameText & "</strike>"

			rsDBfunction.Close
		end if
		set rsDBfunction = nothing
	end function

	function getComments(subID) ' used on _edit pages
		getComments = null
		if not isNull(subID) and subID <> "" then
			rsDB.Open "SELECT commentOnly.comments FROM records.commentOnly WHERE orderID=" & subID, recordsConn, 0,1
			if not rsDB.BOF and not rsDB.EOF then getComments = rsDB("comments")
				getComments = ReverseSQL(getComments)
			rsDB.close
		end if
	end function

	function getAccountNotes(subID) ' used on _edit pages
		getAccountNotes = null
		if not isNull(subID) and subID <> "" then
			rsDB.Open "SELECT accountNoteOnly.accountNotes FROM records.accountNoteOnly WHERE ID=" & subID, recordsConn, 0,1
			if not rsDB.BOF and not rsDB.EOF then getAccountNotes = rsDB("accountNotes")
			rsDB.close
		end if
	end function

	function getfpInfo(subID) ' used on _edit pages
		getfpInfo = null
		if not isNull(subID) and subID <> "" then
			rsDB.Open "select fpInfo from records.fpinfoonly where ID=" & subID, recordsConn, 0,1
			if not rsDB.BOF and not rsDB.EOF then getfpInfo = rsDB("fpInfo")
			rsDB.close
		end if
	end function

	function getfpInfoAsp(subID) ' used on _edit pages
		getfpInfoAsp= null
		if not isNull(subID) and subID <> "" then
			rsDB.Open "select fpInfo from records.aspfpinfoonly where ID=" & subID, recordsConn, 0,1
			if not rsDB.BOF and not rsDB.EOF then getfpInfoAsp= rsDB("fpInfo")
			rsDB.close
		end if
	end function

	function findImageName(subServerFileName,subImageName) ' 4/12/2006
		set subFS = CreateObject("Scripting.FileSystemObject")
	'	Returns the individual image name (not server file )
	'	Will return an empty value ("") if no image is found
		findImageName = ""
	'	Look for an existing image
'		Response.Write("<br>subServerFileName=" & subServerFileName)
'		Response.Write("<br>subImageName=" & subImageName)

		if subFS.FileExists(subServerFileName & ".gif") then ' assign .gif extension to file name
			findImageName = subImageName & ".gif"
		end if

		if subFS.FileExists(subServerFileName & ".jpg") then ' assign .jpg extension to file name
			findImageName = subImageName & ".jpg"
		end if

		set subFS = nothing
	end function

	function deleteImage(subServerFileName,subImageName) ' 11/13/2006
		deleteImage = false
'		fs. object must be set
		if fs.FileExists(subServerFileName & subImageName & ".gif") then
			fs.DeleteFile (subServerFileName & subImageName & ".gif")
			deleteImage = true
		end if
		if fs.FileExists(subServerFileName & subImageName & ".jpg") then
			fs.DeleteFile (subServerFileName & subImageName & ".jpg")
			deleteImage = true
		end if
	end function

	sub accountTypes(subFieldName, subValue) ' 1/22/2006
		if isNull(subValue) then subValue = ""
'		subValue = lCase(subValue)
		dim optionSelect(10)
		if isNumeric(subValue) then optionSelect(subValue) = " selected"
		if subValue = "" then subValue = -1

		Response.Write("<select class='editFormSelectFieldFormat' name='" & subFieldName & "'>" & chr(10))
		Response.Write("<option value=''>- Select an account type</option>" & chr(10))

		if subValue = 0 then Response.Write("<option value='0'" & optionSelect(0) & ">Deleted account")
		Response.Write("<option value='1'" & optionSelect(1) & ">Customer")
		Response.Write("<option value='2'" & optionSelect(2) & ">Croup Leader")

		Response.Write("</select>" & chr(10))
	end sub

	function getAccountTypeText(subAccountType)
		select case subAccountType
			case 0
				getAccountTypeText = "<font color='#990000'><strike>Deleted account</strike></font>"
			case 1
				getAccountTypeText = "<font color='#000000'>Customer</font>"
			case 2
				getAccountTypeText = "<font color='#009900'>Group Leader</font>"
			case 3
				getAccountTypeText = "<font color='#000000'>Seminar Request</font>"
			case 4
				getAccountTypeText = "<font color='#009900'>Book Order</font>"
			case 5
				getAccountTypeText = "<font color='#996600'>Online ASI</font>"
			case 6
				getAccountTypeText = "<font color='#336600'>Online OASI</font>"
			case 7
				getAccountTypeText = "<font color='#336600'>Online ASSET</font>"
			case 8
				getAccountTypeText = "<font color='#660000'>Group Setup Request</font>"
			case 9
				getAccountTypeText = "<font color='#996600'>Results Password Request</font>"
			case 10 ' accountTypeCount+1
				getAccountTypeText = "<font color='#990000'><i>Error:</i> (Blanks)</font>"
			case 11 ' accountTypeCount+2
				getAccountTypeText = "<font color='#990000'><i>Error:</i> (Nulls)</font>"
			case 12 ' accountTypeCount+3
				getAccountTypeText = "<font color='#990000'><i>Error:</i> (Out of range)</font>"
			case else
				getAccountTypeText = "Unknown account type"
		end select
	end function

	function getShipMethodHtml(subFieldName, subValue, subShowMenu,subShowAll) ' 2/5/6
		getShipMethodHtml = ""
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		if isNull(subValue) or subValue = "" then subValue = 0
'		subValue = lCase(subValue)

		if subShowMenu then ' display the form <select id=select1 name=select1> field
			getShipMethodHtml = "<select class='editFormSelectFieldFormat' name='" & subFieldName & "'>" & chr(10)
			getShipMethodHtml = getShipMethodHtml & "<option value=''>- Select a shipping method</option>" & chr(10)

			SQL = "SELECT shipping.shipMethodID, shipping.shipMethod, shipping.displayMethod FROM records.shipping WHERE activeRecord=1 ORDER BY shipOrder;"'  get all ship methods
			rsDBfunction.open SQL, recordsConn, 0, 1
			while not rsDBfunction.eof
		'		subShipMethod = rsDBfunction("shipMethod")
				subDisplayMethod = true
				if not rsDBfunction("displayMethod") then subDisplayMethod = false
				if subShowAll then subDisplayMethod = true ' display all methods

				if subDisplayMethod then
					getShipMethodHtml = getShipMethodHtml & "<option value='" & rsDBfunction("shipMethodID") & "'"
					if cStr(rsDBfunction("shipMethodID")) = cStr(subValue) then getShipMethodHtml = getShipMethodHtml & " selected"
					getShipMethodHtml = getShipMethodHtml & ">" & rsDBfunction("shipMethod")
					if not rsDBfunction("displayMethod") then getShipMethodHtml = getShipMethodHtml & " *"

					getShipMethodHtml = getShipMethodHtml & "</option>" & chr(10)
				end if
				rsDBfunction.MoveNext
			wend
			rsDBfunction.Close
			getShipMethodHtml = getShipMethodHtml & "</select>" & chr(10)

			else ' retrieve the value
				SQL = "SELECT shipping.shipMethod, shipping.displayMethod, shipping.colorCode FROM shipping WHERE shipMethodID=" & subValue'  get all ship methods
				rsDBfunction.open SQL, recordsConn, 0, 1
				if not rsDBfunction.bof and not rsDBfunction.eof then
					getShipMethodHtml = rsDBfunction("shipMethod")
					if not rsDBfunction("displayMethod") then getShipMethodHtml = getShipMethodHtml & " *"
					if not isNull(rsDBfunction("colorCode")) then getShipMethodHtml = "<font color='#" & rsDBfunction("colorCode") & "'>" & getShipMethodHtml & "</font>"

				end if
			'		if not rsDBfunction("displayMethod") then shipMethod = shipMethod & "<font class='fontSmall'>&nbsp;* Admin only method)</font>"

				rsDBfunction.Close

				if getShipMethodHtml = "" or isNull(getShipMethodHtml) then getShipMethodHtml = "No method name"

		end if '

		set rsDBfunction = nothing

	end function

	function getColorDropDownHtml(subFieldName) ' 2/5/6
		subHtml = "<select name='" & subFieldName & "Select' class='editFormSelectFieldFormat' onChange=""document.editForm." & subFieldName & ".value=document.editForm." & subFieldName & "Select.options[document.editForm." & subFieldName & "Select.selectedIndex].value"">" & chr(10)
		subHtml = subHtml & "<option value=''>- Select a color</option>" & chr(10)
		subHtml = subHtml & "<option value='990000'>Red</option>" & chr(10)
		subHtml = subHtml & "<option value='F6B626'>Orange</option>" & chr(10)
		subHtml = subHtml & "<option value='99CC33'>Green</option>" & chr(10)
		subHtml = subHtml & "<option value='33CCFF'>Blue</option>" & chr(10)
		subHtml = subHtml & "<option value='cccccc'>Light grey</option>" & chr(10)
		subHtml = subHtml & "<option value='999999'>Medium grey</option>" & chr(10)
		subHtml = subHtml & "<option value='666666'>Dark grey</option>" & chr(10)
		subHtml = subHtml & "<option value='000000'>Black</option>" & chr(10)
		subHtml = subHtml & "</select>" & chr(10)
		getColorDropDownHtml = subHtml
	end function

	function getMemberIDfromGroupCode(subGroupCode)
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		rsDBfunction.Open "SELECT info.ID FROM log.info WHERE groupCode=" & subGroupCode, logConn,1,1
		getMemberIDfromGroupCode = 0
		if not rsDBfunction.BOF and not rsDBfunction.EOF then ' record(s) found
			getMemberIDfromGroupCode = rsDBfunction("ID")
		end if
		rsDBfunction.close
		set rsDBfunction = nothing
	end function

	function getGroupCodefromMemberID(subID) ' subID = group leader ID
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		rsDBfunction.Open "SELECT info.groupCode FROM log.info WHERE ID=" & subID & " ORDER BY dateClosed ASC, groupCode DESC", logConn,1,1
		getGroupCodefromMemberID = 0
		if not rsDBfunction.BOF and not rsDBfunction.EOF then ' record(s) found
			getGroupCodefromMemberID = rsDBfunction("groupCode")
		end if
		rsDBfunction.close
		set rsDBfunction = nothing
	end function

	function getOrderType(subID,subMenu) ' values: ID, menu
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getOrderType = ""
		if isNull(subID) or subID = "" or not isNumeric(subID) then subID = 0

		select case subMenu
			case "menu" ' make drop down menu html
				rsDBfunction.Open "SELECT orderTypes.orderTypeID, orderTypes.orderType FROM records.orderTypes WHERE orderTypeID > 0 ORDER BY orderTypeID", recordsConn, 0,1

				if not rsDBfunction.BOF and not rsDBfunction.EOF then

					getOrderType = getOrderType & "<select class='editFormSelectFieldFormat' name='orderTypeID'>" & chr(10)
					getOrderType = getOrderType & "<option value=''>- Select a group type</option>" & chr(10)

					while not rsDBfunction.eof
						getOrderType = getOrderType & "<option value='" & rsDBfunction("orderTypeID") & "'"
						if subID = rsDBfunction("orderTypeID") then getOrderType = getOrderType & " selected"
						getOrderType = getOrderType & ">" & rsDBfunction("orderType") & "</option>" & chr(10)
						rsDBfunction.movenext
					wend
					getOrderType = getOrderType & "</select>" & chr(10)
				end if
				rsDBfunction.Close

			case else ' return name
				rsDBfunction.Open "SELECT orderTypes.orderType FROM records.orderTypes WHERE orderTypeID=" & subID, recordsConn, 0,1
				if not rsDBfunction.BOF and not rsDBfunction.EOF then getOrderType = rsDBfunction("orderType")
				rsDBfunction.Close

		end select

		if isNull(getOrderType) then getOrderType = ""
	end function

	function getAdminName(subAdminID)
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getAdminName = "Name Not Available" ' default
		if isNumeric(subAdminID) and subAdminID <> "" then
			rsDBfunction.open "SELECT users.firstName, users.lastName FROM admin.users WHERE ID=" & subAdminID, adminConn,0,1
			if not rsDBfunction.eof then getAdminName = rsDBfunction("firstName") & " " & rsDBfunction("lastName")
			rsDBfunction.close
			if getAdminName = " " then
				getAdminName = "Name Not Available"
				else
					getAdminName = getAdminName & " (#" & subAdminID & ")"
			end if
		end if
		set rsDBfunction = nothing
	end function

	function getGroupName(subGroupCode)
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
'		getGroupName = "Name Not Available" ' default
		if isNumeric(subGroupCode) and subGroupCode <> "" then
			rsDBfunction.open "SELECT info.groupName FROM log.info WHERE groupCode=" & subGroupCode, logConn,0,1
			if not rsDBfunction.eof then getGroupName = rsDBfunction("groupName")
			rsDBfunction.close
		end if
		if getGroupName = "" or isNull(getGroupName) then getGroupName = "Name Not Available"
		set rsDBfunction = nothing
	end function

'	+++++	Used to return the number of evaluator records in a 360 feedback group
	function getEvaluatorCount(subGroupCode,subSex) ' subSex: 0=both, 1=males, 2=females
'		Returns: -1 = not a 360 group, 0 = valid 360 feedback group, no evaluators, 1+ = evaluators on file
		getEvaluatorCount = -1 ' default bad group code error
		if isNull(subGroupCode) or subGroupCode = "" then exit function
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		subSex=CStr(subSex)
		rsDBfunction.open "SELECT info.logID FROM log.info WHERE asi360Allowed=1 and groupTypeID=2 AND groupCode=" & subGroupCode, logConn,0,1
		if not rsDBfunction.bof and not rsDBfunction.eof then ' it is a 360 group
			getEvaluatorCount = 0 ' valid 360 feedback group, no evaluators as default
		end if
		rsDBfunction.close

		if getEvaluatorCount = 0 then ' count evaluator inventories

			select case subSex
				case "1" ' males
					subSqlWhere = " AND sex=1"

				case "2" ' females
					subSqlWhere = " AND sex=2"
					
				'add nonbinary 01262020
				case "3" ' nonbinary
					subSqlWhere = " AND sex=3"

				case else ' both
					subSqlWhere = ""

			end select

			subSQL = "SELECT COUNT(contact.ID) AS recordsInGroup FROM instruments.contact INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE (lblVersion='13EM' OR lblVersion='13EF') AND activeRecord=1 AND groupCode=" & subGroupCode
			subSQL = subSQL & subSqlWhere
'			Response.Write("<br>subSQL=" & subSQL)

			rsDBfunction.open subSQL, instConn,0,1
			if not rsDBfunction.eof then
				getEvaluatorCount = 0
				if not isNull(rsDBfunction("recordsInGroup")) then getEvaluatorCount = CInt(rsDBfunction("recordsInGroup"))
				if isNull(getEvaluatorCount) or getEvaluatorCount < 1 then getEvaluatorCount = 0
			end if
			rsDBfunction.close

		end if

		set rsDBfunction = nothing
	end function

'	+++++	Used to return the number of aspirational evaluator records in a aspirational 360 feedback group
	function getAspEvaluatorCount(subGroupCode,subSex) ' subSex: 0=both, 1=males, 2=females
'		Returns: -1 = not a 360 group, 0 = valid 360 feedback group, no evaluators, 1+ = evaluators on file
		getAspEvaluatorCount = -1 ' default bad group code error
		if isNull(subGroupCode) or subGroupCode = "" then exit function

		set rsDBfunction = Server.CreateObject("ADODB.Recordset")

		rsDBfunction.open "SELECT info.logID FROM log.info WHERE aspAsi360Allowed=1 and groupTypeID=2 AND groupCode=" & subGroupCode, logConn,0,1
		if not rsDBfunction.bof and not rsDBfunction.eof then ' it is an A-360 group
			getAspEvaluatorCount = 0 ' valid A-360 feedback group, no evaluators as default
		end if
		rsDBfunction.close

		if getAspEvaluatorCount = 0 then ' count evaluator inventories

			select case subSex
				case "1" ' males
					subSqlWhere = " AND sex=1"

				case "2" ' females
					subSqlWhere = " AND sex=2"
					
				'add nonbinary 01262020
				case "3" ' nonbinary
					subSqlWhere = " AND sex=3"

				case else ' both
					subSqlWhere = ""

			end select

			subSQL = "SELECT COUNT(contact.ID) AS recordsInGroup FROM instruments.contact INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE (lblVersion='13AEM' OR lblVersion='13AEF') AND activeRecord=1 AND groupCode=" & subGroupCode
			subSQL = subSQL & subSqlWhere
'			Response.Write("<br>subSQL=" & subSQL)

			rsDBfunction.open subSQL, instConn,0,1
			if not rsDBfunction.eof then
				getAspEvaluatorCount = 0
				if not isNull(rsDBfunction("recordsInGroup")) then getAspEvaluatorCount = CInt(rsDBfunction("recordsInGroup"))
				if isNull(getAspEvaluatorCount) or getAspEvaluatorCount < 1 then getAspEvaluatorCount = 0
			end if
			rsDBfunction.close

		end if

		set rsDBfunction = nothing
	end function

'	+++++	Used to return the number of evaluator records in a date period
	function getPeriodEvaluatorCount(startDate, endDate, groupCodeStart, groupCodeEnd, deActivated, noActiveRecord, groupList)
		'Returns: 0+ 360 evaluators
		getPeriodEvaluatorCount = 0 ' default 360 evaluator count
		if groupList="" then Exit Function
		if isNull(startDate) or startDate = "" then startDate="1/1/1980" else startDate=cstr(startDate)
		if isNull(endDate) or endDate = "" then endDate="1/1/2099" else endDate=cstr(endDate)
		if isNull(deActivated) or deActivated = "" or deActivated <> 1 then deActivated=0
		if isNull(noActiveRecord) or noActiveRecord = "" or noActiveRecord <> 1 then noActiveRecord=0
		if isNull(groupCodeStart) or groupCodeStart = "" then groupCode = 0
		if isNull(groupCodeEnd) or groupCodeEnd = "" then groupCodeEnd = 99999

		set rsDBfunction = Server.CreateObject("ADODB.Recordset")

		subSQL = "SELECT COUNT(contact.ID) as count360 FROM instruments.contact INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE (lblVersion='13EM' OR lblVersion='13EF') "
		if noActiveRecord = 0 then
			if deActivated=0 then
				subSQL = subSQL & " AND activeRecord=1"
			else
				subSQL = subSQL & " AND activeRecord=0"
			end if
		end if
		subSQL = subSQL & " AND groupCode > " & groupCodeStart & " AND groupCode < " & groupCodeEnd
		if deActivated=0 then
			subSQL = subSQL & " AND (dateAdded >= '" & formatDate(startDate) & "' and dateAdded <= '" & formatDate(endDate) & "')"
		else
			subSQL = subSQL & " AND (dateDeleted >= '" & formatDate(startDate) & "' and dateDeleted <= '" & formatDate(endDate) & "')"
		end if
		groupList = replace(groupList,";",",")
		subSQL = subSQL & " AND groupCode in (" & groupList & ")"
		rsDBfunction.open subSQL, instConn,0,1
		getPeriodEvaluatorCount = CLng(rsDBfunction("count360"))
		rsDBfunction.close
		set rsDBfunction = nothing
	end function

'	+++++	Used to return the number of evaluator records in a date period
	function getPeriodAspEvaluatorCount(startDate, endDate, groupCodeStart, groupCodeEnd, deActivated, noActiveRecord, groupList)
		'Returns: 0+ 360 evaluators
		getPeriodAspEvaluatorCount = 0 ' default 360 evaluator count
		if groupList="" then Exit Function
		if isNull(startDate) or startDate = "" then startDate="1/1/1980" else startDate=cstr(startDate)
		if isNull(endDate) or endDate = "" then endDate="1/1/2099" else endDate=cstr(endDate)
		if isNull(deActivated) or deActivated = "" or deActivated <> 1 then deActivated=0
		if isNull(noActiveRecord) or noActiveRecord = "" or noActiveRecord <> 1 then noActiveRecord=0
		if isNull(groupCodeStart) or groupCodeStart = "" then groupCode = 0
		if isNull(groupCodeEnd) or groupCodeEnd = "" then groupCodeEnd = 99999

		set rsDBfunction = Server.CreateObject("ADODB.Recordset")

		subSQL = "SELECT COUNT(contact.ID) as count360 FROM instruments.contact INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE (lblVersion='13AEM' OR lblVersion='13AEF') "
		if noActiveRecord = 0 then
			if deActivated=0 then
				subSQL = subSQL & " AND activeRecord=1"
			else
				subSQL = subSQL & " AND activeRecord=0"
			end if
		end if
		subSQL = subSQL & " AND groupCode > " & groupCodeStart & " AND groupCode < " & groupCodeEnd
		if deActivated=0 then
			subSQL = subSQL & " AND (dateAdded >= '" & formatDate(startDate) & "' and dateAdded <= '" & formatDate(endDate) & "')"
		else
			subSQL = subSQL & " AND (dateDeleted >= '" & formatDate(startDate) & "' and dateDeleted <= '" & formatDate(endDate) & "')"
		end if
		groupList = replace(groupList,";",",")
		subSQL = subSQL & " AND groupCode in (" & groupList & ")"
		rsDBfunction.open subSQL, instConn,0,1
		getPeriodAspEvaluatorCount = CLng(rsDBfunction("count360"))
		rsDBfunction.close
		set rsDBfunction = nothing
	end function

	function validateEmail(email)
		'validate email
		Dim re
		if len(email) < 6 or isNull(email) then
			validateEmail = false
		else
			Set re = new RegExp
			re.Pattern = "^(([^<>()[\]\\.,;:\s@\""]+(\.[^<>()[\]\\.,;:\s@\""]+)*)|(\"".+\""))@((\[[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\])|(([a-zA-Z\-0-9]+\.)+[a-zA-Z]{2,}))$"
			validateEmail = re.Test(email)
			set re = nothing
		end if
	end function

	function generateRandomString(intMinPWLength, intMaxPWLength)
		dim intStrLength, intLoop, intCharType, strTxt
		Randomize
		intStrLength = int((intMaxPWLength - intMinPWLength + 1) * Rnd + intMinPWLength)
		if intStrLength < intMinPWLength then intStrLength = intMinPWLength
		if intStrLength > intMaxPWLength then intStrLength = intMaxPWLength
		for intLoop = 1 To intStrLength
			Randomize
			select case intLoop
				case 1
					intCharType = 2 'get uppercase letter
				case 2
					intCharType = 3 'get one number (0-9)
				case 3
					intCharType = 1 'get lowercase letter
				case else
					intCharType = Int((3 * Rnd) + 1)
			end select

			select case intCharType
				case 1
					Randomize
					s_l = 1
					s_c = "#"
					do
						s_c = CHR(Int((25 * Rnd) + 97)) '(a-z)
						s_l = s_l + 1
					loop while (s_c="l" or s_c="o" or s_c="q" or s_c="g" or s_c="j")  and s_l < 10
					strTxt = strTxt & s_c '(a-z)
				case 2
					Randomize
					s_l = 1
					s_c = "#"
					do
						s_c = CHR(Int((25 * Rnd) + 65)) 'A-Z
						s_l = s_l + 1
					loop while (s_c="O" or s_c="I" or s_c="Q")  and s_l < 10
					strTxt = strTxt & s_c ' (A-Z)
				case 3
					Randomize
					s_l = 1
					s_c = "#"
					do
						s_c = CHR(Int((9 * Rnd) + 48)) '0-9
						s_l = s_l + 1
					loop while (s_c="0" or s_c="1")  and s_l < 10

					strTxt = strTxt & s_c ' (0-9)
			end select
		next

		generateRandomString = strTxt
	end function

	function get360Count1(grp, actRcd)
		dim sub360SQL1
		if isNull(grp) or grp=Null or grp=Empty then grp = 0
		if not isNumeric(grp) or grp < 1 or grp="" then
			get360Count1 = 0
		else
			if actRcd = -1 then 'false
				sub360SQL1Where = " AND activeRecord=false"
			elseif actRcd = 1 then 'true
				sub360SQL1Where = " AND activeRecord=true"
			else 'either false or true
				sub360SQL1Where = ""
			end if
			sub360SQL1 = "SELECT COUNT(contact.ID) AS recordsInGroup FROM contact INNER JOIN demog ON contact.ID=demog.ID WHERE (lblVersion='13EM' OR lblVersion='13EF') "
			sub360SQL1 = sub360SQL1 & sub360SQL1Where & " AND groupCode=" & cStr(grp)

			set rsDB360function1 = Server.CreateObject("ADODB.Recordset")
			rsDB360function1.open sub360SQL1, instConn,0,1
			get360Count1 = 0
			if not rsDB360function1.eof then
				get360Count1 = rsDB360function1("recordsInGroup")
				if get360Count1 = "" or isNull(get360Count1) then get360Count1 = 0
			end if

			rsDB360function1.close
			set rsDB360function1 = nothing
		end if
	end function

	function getAsp360Count1(grp, actRcd)
		dim sub360SQL1
		if isNull(grp) or grp=Null or grp=Empty then grp = 0
		if not isNumeric(grp) or grp < 1 or grp="" then
			getAsp360Count1 = 0
		else
			if actRcd = -1 then 'false
				sub360SQL1Where = " AND activeRecord=false"
			elseif actRcd = 1 then 'true
				sub360SQL1Where = " AND activeRecord=true"
			else 'either false or true
				sub360SQL1Where = ""
			end if
			sub360SQL1 = "SELECT COUNT(contact.ID) AS recordsInGroup FROM contact INNER JOIN demog ON contact.ID=demog.ID WHERE (lblVersion='13AEM' OR lblVersion='13AEF') "
			sub360SQL1 = sub360SQL1 & sub360SQL1Where & " AND groupCode=" & cStr(grp)

			set rsDB360function1 = Server.CreateObject("ADODB.Recordset")
			rsDB360function1.open sub360SQL1, instConn,0,1
			getAsp360Count1 = 0
			if not rsDB360function1.eof then
				getAsp360Count1 = rsDB360function1("recordsInGroup")
				if getAsp360Count1 = "" or isNull(getAsp360Count1) then getAsp360Count1 = 0
			end if

			rsDB360function1.close
			set rsDB360function1 = nothing
		end if
	end function

	function RegExStr(str, pattern, replacement)
		Set regEx = New RegExp
		regEx.Global = True
		regEx.Pattern = pattern
		RegExStr = regEx.Replace(str,replacement)
		Set regEx = Nothing
	end function

	function fnGraphColor()
		dim sel
		sel = "<option value=''>ASI default</option>" & _
		"<option value='0099FF'>Lt Blue *</option>" & _
		"<option value='00FFFF'>Aqua</option>" & _
		"<option value='008080'>Teal</option>" & _
		"<option value='0000FF'>Blue</option>" & _
		"<option value='000080'>Navy</option>" & _
		"<option value='000099'>Dk BLue</option>" & _
		"<option value='800080'>Purple</option>" & _
		"<option value='FFFF00'>Yellow</option>" & _
		"<option value='FF9900'>Orange</option>" & _
		"<option value='00FF00'>Lime</option>" & _
		"<option value='008000'>Green</option>" & _
		"<option value='808000'>Olive</option>" & _
		"<option value='289606'>Dk Green</option>" & _
		"<option value='FFFFFF'>White</option>" & _
		"<option value='C0C0C0'>Silver</option>" & _
		"<option value='CCCCCC'>Lt Gray *</option>" & _
		"<option value='787878'>Med Gray</option>" & _
		"<option value='333333'>Dk Gray</option>" & _
		"<option value='000000'>Black</option>" & _
		"<option value='FF0000'>Red</option>" & _
		"<option value='FF00FF'>Fuchsia</option>" & _
		"</select>"
		fnGraphColor = sel
	end function

	Function i_ConvertToInt(val)
		On Error Resume Next
		i_ConvertToInt = CInt(val)
		If Err.Number <> 0 Then
			i_ConvertToInt = 0
			Err.Clear
		End If
		On Error Goto 0
	End Function

'figure out percentage of actual/expected
	function assessmentPercent(assessmentCount,assessmentUsers)
		if assessmentUsers = 0 then
			assessmentPercent = 0
			else if assessmentCount = 0 then
				else
				assessmentPercent = (assessmentCount/assessmentUsers)
				if assessmentPercent>1 then
				assessmentPercent = 1
				end if
			end if
			assessmentPercent = round(assessmentPercent*100)
		end if
	end function

	'check whether a given number is even or odd.
	Function IsEven(ByVal numberToCheck)
	  If numberToCheck Mod 2 = 0 Then
		IsEven = True
	  Else
		IsEven = False
	  End if
	End Function

	'Our Function generatePassword accepts two parameters 'passwordLength' and 'format'
	'passwordLength will obviously determine the password length.
	'The aplhanumeric character set is assigned to the variable sDefaultChars
	'format determines which set of characters to choose from
	Function generatePassword(passwordLength)
	'Declare variables
	Dim sDefaultChars
	Dim iCounter
	Dim sMyPassword
	Dim iPickedChar
	Dim iDefaultCharactersLength
	Dim iPasswordLength

	'Initialize variables
	'select case format
		'case "UC" 'uppercase
			'sDefaultChars = "ABCDEFGHJKMNPQRSTUVXYZ"
		'case "NUM" 'uppercase
			'sDefaultChars = "23456789"
		'case else
		sDefaultChars="abcdefghijkmnopqrstuvxyzABCDEFGHJKMNPQRSTUVXYZ23456789"
	'end select
	iPasswordLength=passwordLength
	iDefaultCharactersLength = Len(sDefaultChars)
	Randomize'initialize the random number generator
	'Loop for the number of characters password is to have
	For iCounter = 1 To iPasswordLength
	'Next pick a number from 1 to length of character set
	iPickedChar = Int((iDefaultCharactersLength * Rnd) + 1)
	'Next pick a character from the character set using the random number iPickedChar
	'and Mid function
	sMyPassword = sMyPassword & Mid(sDefaultChars,iPickedChar,1)
	Next
	generatePassword = sMyPassword
	End Function
'	Response.write generatePassword(6) 'Call the function & pass in 6 as the parameter

	Function asp_Wait(nMilliseconds) 'function to make asp code wait x amount of time
		Dim oShell
		Set oShell= Server.CreateObject("WScript.Shell")
		Call oShell.run("ping 1.1.1.1 -n 1 -w " & nMilliseconds,1,TRUE)  '' Option TRUE: Wait until ping is complete
	End Function


	function testPasswordStrength(newPassword)
		Dim re
		if len(newPassword) < 8 or len(newPassword) > 32 then 'check password length
			testPasswordStrength = false
		else
			Set re = new RegExp
			re.Pattern = "(?=.*[a-z])(?=.*[A-Z])(?=.*[\d])" 'password must contain at least one uppercase, one lowercase, one digit
			testPasswordStrength = re.Test(newPassword)
			set re = nothing
		end if
	end function

	function updatePassword(newPassword)
		accountID = session("accountID")
		Set rsDB5 = Server.CreateObject("ADODB.Recordset")
		SQL5 = "SELECT ID,email,password,passwordRecoveryKey,passwordRecoveryDate,salt,passwordHash FROM records.account WHERE ID = " & accountID
		rsDB5.Open SQL5, recordsConn, 1,3
			if rsDB5.EOF and rsDB5.BOF then
				response.Redirect("account_secure_login.asp?task=displayNotice&notice=msgText1")
				else

				Dim passwordHash,passwordSalt,strHash,newPasswordEncrypted

				passwordSalt = generatePassword(16)
				saltedPassword = passwordSalt & newPassword
				passwordHash = HashString(saltedPassword)

'				accountID = rsDB5("ID")
				userName = rsDB5("email")
				rsDB5("salt") = passwordSalt
				rsDB5("passwordHash") = passwordHash
				rsDB5("password") = Null 'clear this field in case old password still exists
				rsDB5("passwordRecoveryKey") = Null
				rsDB5("passwordRecoveryDate") = Null
				rsDB5.Update
				rsDB5.Close
				set rsDB5 = Nothing

				emailSubjectContent = "CLI - Certified Associate Account Password Changed"
				emailBodyContent = "<table align='center' style='width:600px; border:1px solid #cccccc;'><tr><td align='center' style='border-bottom:1px solid #cccccc;'><a href='http://" & Application("domainName") & "'><img src='//" & Application("domainName") & "/images/logo_cli_gradient.jpg'></a></td></tr><tr><td>"
				emailBodyContent = emailBodyContent & "<p>This is an automatic courtesy notification that your password for the <a href='//" & Application("domainName") & "/tools/account_login.asp'>Certified Associates' Resource Center</a> has been changed.  There is nothing else to do at this point.<br><br>Please note that IF YOU DID NOT initiate this password change, or you feel your account has been compromised, <a href='https://" & Application("domainName") & "/about/#contact'>please contact CLI immediately</a>.</p></td></tr></table>"
				call sendEmail(userName,Application("companyName") & "<" & application("mainEmail") & ">",emailSubjectContent,emailBodyContent,1)
			end if
	end function

	Function HashString(strValue)
	  Dim aBytes
	  Dim aBinResult

	  Set oEncoding = CreateObject("System.Text.UTF8Encoding")
	  Set oCrypt = Server.CreateObject("System.Security.Cryptography.SHA512Managed")

	  aBytes = oEncoding.GetBytes_4(strValue)
	  aBinResult = oCrypt.ComputeHash_2((aBytes))

	  HashString = BinToHexString(aBinResult)

	End Function

	Function BinToHexString(rabyt)
	  Dim xml: Set xml = CreateObject("MSXML2.DOMDocument.3.0")

	  xml.LoadXml "<root />"
	  xml.documentElement.dataType = "bin.hex"
	  xml.documentElement.nodeTypedValue = rabyt

	  BinToHexString = Replace(xml.documentElement.Text, VbLf, "")

	End Function

	function graphLinkHtml(subLblVer,subCount,subID)
		subGraphAllowed = true ' default always allow graph no matter how many records
		graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?lbl=" & subLblVer & "' class='linkMed' target='_blank'>"

		select case subLblVer
			case "13EG"
				graphVersion = "Evaluator Inventory (360&deg; ASI)"
				subImageName = "graph_sample_asi_group_comp.gif" ' make
				subLblType = "360" ' "Evaluator"
				subGraphAllowed = false

			case "13AEG"
				graphVersion = "Aspirational Evaluator Inventory (360&deg; ASI)"
				subImageName = "graph_sample_asi_group_comp.gif" ' make
				subLblType = "360" ' "Evaluator"
				subGraphAllowed = false

			case "13EM"
				graphVersion = "Male Evaluator graph (360&deg; ASI)"
				subImageName = "graph_sample_asi_male_comp.gif"
				subLblType = "Male 360"
				subGraphAllowed = false

			case "13AEM"
				graphVersion = "Male Aspirational Evaluator graph (360&deg; ASI)"
				subImageName = "graph_sample_asi_male_comp.gif"
				subLblType = "Male 360"
				subGraphAllowed = false

			case "13EF"
				graphVersion = "Female Evaluator graph (360&deg; ASI)"
				subImageName = "graph_sample_asi_female_comp.gif"
				subLblType = "Female 360"
				subGraphAllowed = false

			case "13AEF"
				graphVersion = "Female Aspirational Evaluator graph (360&deg; ASI)"
				subImageName = "graph_sample_asi_female_comp.gif"
				subLblType = "Female 360"
				subGraphAllowed = false

			case "13EMF"' overlay
				graphVersion = "Male / Female Evaluator Overlay graph (360&deg; ASI)"
				subImageName = "graph_sample_asi_m_f_overlay.gif"
				subLblType = "360"
				subGraphAllowed = false

			case "13AEMF"' overlay
				graphVersion = "Male / Female Aspirational Evaluator Overlay graph (360&deg; ASI)"
				subImageName = "graph_sample_asi_m_f_overlay.gif"
				subLblType = "360"
				subGraphAllowed = false

			case "13R"
				graphVersion = "Individual Inventory (ASI)"
				subImageName = "graph_sample_asi_group_comp.gif" ' make
				subLblType = "ASI"

			case "13AR"
				graphVersion = "Individual Aspirational Inventory (ASI)"
				subImageName = "graph_sample_asi_group_comp.gif" ' make
				subLblType = "A-ASI"

			case "13O"
				graphVersion = "Organizational Inventory (OASI)"
				subImageName = "graph_sample_oasi_group_comp.gif" ' make
				subLblType = "OASI"

			case "13AO"
				graphVersion = "Organizational Aspirational Inventory (OASI)"
				subImageName = "graph_sample_oasi_group_comp.gif" ' make
				subLblType = "A-OASI"

			case "13G"
				graphVersion = "Group Composite graph (ASI)"
				subImageName = "graph_sample_asi_group_comp.gif"
				subLblType = "ASI"
				subGraphAllowed = false

			case "13AG"
				graphVersion = "Aspirational Group Composite graph (ASI)"
				subImageName = "graph_sample_asi_group_comp.gif"
				subLblType = "A-ASI"
				subGraphAllowed = false

			case "13AGO"
				graphVersion = "Aspirational Group Composite graph (OASI)"
				subImageName = "graph_sample_asi_group_comp.gif"
				subLblType = "A-OASI"
				subGraphAllowed = false

			case "13M"
				graphVersion = "Male Composite graph (ASI)"
				subImageName = "graph_sample_asi_male_comp.gif"
				subLblType = "Male ASI"
				subGraphAllowed = false

			case "13AM"
				graphVersion = "Aspirational Male Composite graph (ASI)"
				subImageName = "graph_sample_asi_male_comp.gif"
				subLblType = "A-Male ASI"
				subGraphAllowed = false

			case "13F"
				graphVersion = "Female Composite graph (ASI)"
				subImageName = "graph_sample_asi_female_comp.gif"
				subLblType = "A-Female ASI"
				subGraphAllowed = false

			case "13AF"
				graphVersion = "Aspirational Female Composite graph (ASI)"
				subImageName = "graph_sample_asi_female_comp.gif"
				subLblType = "A-Female ASI"
				subGraphAllowed = false

			case "13GO"
				graphVersion = "Group Composite graph (OASI)"
				subImageName = "graph_sample_asi_group_comp.gif"
				subLblType = "OASI"
				subGraphAllowed = false

			case "13MO"
				graphVersion = "Male Composite graph (OASI)"
				subImageName = "graph_sample_asi_male_comp.gif"
				subLblType = "Male OASI"
				subGraphAllowed = false

			case "13FO"
				graphVersion = "Female Composite graph (OASI)"
				subImageName = "graph_sample_asi_female_comp.gif"
				subLblType = "Female OASI"
				subGraphAllowed = false

			case "13C"
				graphVersion = "Database Composite"
				subImageName = "graph_sample_dbcomp.gif"
				subLblType = "DBC"
				subGraphAllowed = false

			case "13CM"
				graphVersion = "Database Composite and Male Group Composite"
				subImageName = "graph_sample_dbcomp_male.gif"
				subLblType = "Male ASI"
				subGraphAllowed = false
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?subID=" & subID & "C&lbl=" & subLblVer & "' class='linkMed' target='_blank'>"

			case "13CF"
				graphVersion = "Database Composite and Female Group Composite"
				subImageName = "graph_sample_dbcomp_female.gif"
				subLblType = "Female ASI"
				subGraphAllowed = false
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?subID=" & subID & "C&lbl=" & subLblVer & "' class='linkMed' target='_blank'>"

			case "13A"
				graphVersion = "Situational Inventory (ASSET)"
				subImageName = "graph_sample_asset.gif"
				subLblType = "ASSET"
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & subID & "A&lbl=" & subLblVer & "' class='linkMed' target='_blank'>"


			case "13TA"
				graphVersion = "Situational Inventory (Asset-T)"
				subImageName = "graph_sample_asset.gif"
				subLblType = "ASSET Task"
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & subID & "TA&lbl=" & subLblVer & "' class='linkMed' target='_blank'>"


			case "13PA"
				graphVersion = "Situational Inventory (Asset-P)"
				subImageName = "graph_sample_asset.gif"
				subLblType = "ASSET Position"
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & subID & "PA&lbl=" & subLblVer & "' class='linkMed' target='_blank'>"


			case "13SAG"
				graphVersion = "Situational Inventory (ASSET) and Group Composite"
				subImageName = "graph_sample_asset_male.gif"
				subLblType = "ASI's and Group ASSET"
				subGraphAllowed = false
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?subID=" & subID & "A&lbl=" & subLblVer & "' class='linkMed' target='_blank'>"

			case "13SAM"
				graphVersion = "Situational Inventory (ASSET) and Male Group Composite"
				subImageName = "graph_sample_asset_male.gif"
				subLblType = "Male ASI"
				subGraphAllowed = false
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?subID=" & subID & "A&lbl=" & subLblVer & "' class='linkMed' target='_blank'>"

			case "13SAF"
				graphVersion = "Situational Inventory (ASSET) and Female Group Composite"
				subImageName = "graph_sample_asset_female.gif"
				subLblType = "Female ASI"
				subGraphAllowed = false
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?subID=" & subID & "A&lbl=" & subLblVer & "' class='linkMed' target='_blank'>"

			case "13MF"' overlay
				graphVersion = "Male / Female Overlay graph (ASI)"
				subImageName = "graph_sample_asi_m_f_overlay.gif"
				subLblType = "ASI"
				subGraphAllowed = false
		'
			case "13MFO" ' overlay
				graphVersion = "Male / Female Overlay graph (OASI)"
				subImageName = "graph_sample_asi_m_f_overlay.gif"
				subLblType = "OASI"
				subGraphAllowed = false

			case "13AMF"' overlay
				graphVersion = "Male / Female Overlay graph (ASI)"
				subImageName = "graph_sample_asi_m_f_overlay.gif"
				subLblType = "A-ASI"
				subGraphAllowed = false
		'
			case "13AMFO" ' overlay
				graphVersion = "Male / Female Overlay graph (OASI)"
				subImageName = "graph_sample_asi_m_f_overlay.gif"
				subLblType = "A-OASI"
				subGraphAllowed = false

			case "13ROO"' overlay
				graphVersion = "ASI Group Composite / OASI Group Composite Overlay"
				subImageName = "graph_sample_asi_oasi_overlay.gif"
				subLblType = "ASI"
				subGraphAllowed = false

			case "13MOO"' overlay
				graphVersion = "OASI Group Composite / Male ASI's Overlay"
				subImageName = "graph_sample_oasi_male_overlay.gif"
				subLblType = "Male ASI"
				subGraphAllowed = false

			case "13FOO"' overlay
				graphVersion = "OASI Group Composite / Female ASI's Overlay"
				subImageName = "graph_sample_oasi_female_overlay.gif"
				subLblType = "Female ASI"
				subGraphAllowed = false

			case "13AROO"' overlay
				graphVersion = "ASI Group Composite / OASI Group Composite Overlay"
				subImageName = "graph_sample_asi_oasi_overlay.gif"
				subLblType = "A-ASI"
				subGraphAllowed = false

			case "13AMOO"' overlay
				graphVersion = "OASI Group Composite / Male ASI's Overlay"
				subImageName = "graph_sample_oasi_male_overlay.gif"
				subLblType = "Male A-ASI"
				subGraphAllowed = false

			case "13AFOO"' overlay
				graphVersion = "OASI Group Composite / Female ASI's Overlay"
				subImageName = "graph_sample_oasi_female_overlay.gif"
				subLblType = "Female A-ASI"
				subGraphAllowed = false
			end select

		if subCount < minRecordCount then ' not enough records
			if not subGraphAllowed then ' do not link and display X image
				graphLinkHtml = ""
				subImageName = replace(subImageName,".gif","_x.gif")
			end if
		end if

		'added logic when lblver not setup, therefore no image or lbl type
		if subImageName = "" then
			subImageName="spacer.gif"
			if subLblType = "" then subLblType=subLblVer
			graphLinkHtml = ""
			graphLinkHtml = graphLinkHtml & "<img src='../images/" & subImageName & "' height='93' width='100' class='imageStyle1' border='0'>"
		else
			graphLinkHtml = graphLinkHtml & "<img src='../images/" & subImageName & "' class='imageStyle1' border='0'>"
		end if
		graphLinkHtml = graphLinkHtml & "<br><b>" & formatS(subCount,subLblType,subLblType & "'s") & "</b> <span class='glyphicon glyphicon-new-window'></span><br></a>"
		'graphLinkHtml = graphLinkHtml & "<br><b>" & formatS(subCount,subLblType,subLblType & "'s") & "-" & subLblVer & "</b><br></a>" 'jw testing

	end function

sub fillDefaultValueTinyInt(rsDBAF)
		For Each field_fr In rsDBAF.fields
		        ' Get the matching field in the "to" table.
		        On Error Resume Next
			if (field_fr.Type=16) AND (field_fr.DefinedSize=1) then
				field_fr.Value=0
			End if
		Next
end sub

Function BoolToInt(BVal)
	if isNull(BVal) then
		BoolToInt=0
	elseif CBool(BVal) then
		BoolToInt=1
	else
		BoolToInt=0
	end if
End Function

Function Escape(sString)
    'Replace any Cr and Lf to <br>
    if not isNull(sString) then
	    strReturn = Replace(sString , vbCrLf, "<p>")     : 'visual basic carriage return line feed     ***********\
	    strReturn = Replace(strReturn , vbCr , "<p>")     : 'visual basic carriage return               *********These 3 are line breaks hence <BR>
	    strReturn = Replace(strReturn , vbLf , "<p>")     : 'visual basic line feed          ***********/
			strReturn	= Replace(strReturn,"<br>","<p>")
	'    strReturn = Replace(strReturn, "'", "''")          : 'Single quote changed to 2 single quotes ASP knows what to do
	    Escape = strReturn
	   end if
End Function

Function languageGetText(pageID,sectionCode,languageSelect)
	if languageSelect = "" then languageSelect = "lang_usa"
	SQL1 = "SELECT * FROM language.foreign_text WHERE page_id = '" & pageID & "' AND section_code = '" & sectionCode & "' "
	set rsDB1 = Server.CreateObject("ADODB.Recordset")
	rsDB1.Open SQL1, languageConn, 1, 3
	Do While not rsDB1.EOF   'get language text
		languageGetText = Escape( rsDB1( languageSelect ) )'convert line breaks to html breaks
		if ( languageGetText = "" OR isNull(languageGetText) ) then
			languageGetText = Escape( rsDB1("lang_usa" ))'convert line breaks to html breaks
		end if
		rsDB1.MoveNext
	Loop
	rsDB1.Close
End Function


' converts a VBScript date to an Unix timestamp
' usage example: date2epoch(Now())
Function date2epoch(myDate)
	date2epoch = DateDiff("s", "01/01/1970 00:00:00", myDate)
end Function

Function getRCGroupList(memberID)
	set rsDB00 = Server.CreateObject("ADODB.Recordset")
	SQL = "SELECT info.logID, info.groupName, info.groupCode FROM log.info WHERE info.ID = " & memberID & " AND info.activeRecord = 1 AND info.dateClosed IS NULL ORDER BY groupName ASC"
	rsDB00.Open SQL, logConn,1,1
	getRCGroupList = getRCGroupList & "<li><a href='/tools/groups.asp'>View All Groups</a></li>"
	getRCGroupList = getRCGroupList & "<li role='separator' class='divider'></li>"
	getRCGroupList = getRCGroupList & "<li><span href='/tools/groups.asp' class='disabledOpenGroupsLink'>Open Groups</span></li>"
	if not rsDB00.BOF and not rsDB00.EOF then ' display records
		while not rsDB00.EOF
			logIDForList = rsDB00("logID")			
			gcForList = rsDB00("groupCode")		
			gnForList = rsDB00("groupName")
			getRCGroupList = getRCGroupList & "<li><a href='/tools/reports_group_summary4.asp?gc=" & gcForList & "'>" & gnForList & " | <em>#" & gcForList & "</em></a></li>"
			rsDB00.MoveNext
		wend
		rsDB00.close
		else ' no groups found
			getRCGroupList = getRCGroupList & "<li><a href='#'>No open groups</a></li>"
	end if
end function

function checkJobStatus(job_name)
	set rsDB = Server.CreateObject("ADODB.Recordset")
	Dim SQL
	SQL = "SELECT jobs.* FROM admin.jobs WHERE job_name = '"&job_name&"' AND "
	SQL = SQL & "(DATEPART(yy, date_ran) = " & year(now) & ") AND "
	SQL = SQL & "(DATEPART(mm, date_ran) = " & month(now)&  ") AND "
	SQL = SQL & "(DATEPART(dd, date_ran) = " & day(now) & ")"

	rsDB.Open SQL,adminConn,0,1
	while not rsDB.eof
		results = "1"
	rsDB.MoveNext
	wend
	rsDB.Close
	if results then
		checkJobStatus = true
	end if 
end function
%>
