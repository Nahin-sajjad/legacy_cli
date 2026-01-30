<%
'	ver 7.0 4/12/6, 2/10/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	<!--#include virtual='/ssi/functions_extras.asp'-->

'	Functions & subs
'	currencyTest()
'	setDate()
'	addSpace()
'	displayMsg()
'	displayValidationMsg()
'	getCountryName()
'	showLearnedAbout()
'	showOption()
'	showStates() ' 2/10/2007
'	showCountries()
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

	function currencyTest(theAmount)
		if isNumeric(theAmount) then
			currencyTest = formatCurrency(theAmount,2,-1,0,-1)
			else
				currencyTest = "N/A"
		end if
	end function

	function setDate(theDate)' 10/10/2001
		if isDate(theDate) then ' turn 7/26/2001 into 7/26/01
			setDate = month(theDate) & "/" & day(theDate) & "/" & right(theDate,2)
			else
				setDate = "&nbsp;"
		end if		
	end function

	function addSpace(theField)
		if isNull(theField) then theField = "&nbsp;"
		addSpace = theField
	end function
	
	function displayMsg(msgText) ' 11/12/2006
		if msgText <> "" then
			iconHtml = "<img src='../images/system/icon_check.gif'>"
			if inStr(lcase(msgText),"error") or inStr(lcase(msgText),"no actions") or inStr(lcase(msgText),"please enter") or inStr(lcase(msgText),"no account") or inStr(lcase(msgText),"please tell") or inStr(lcase(msgText),"not be found") or inStr(lcase(msgText),"not valid") then iconHtml = "<img src='../images/system/icon_ex.gif' align='middle'>"
			
			Response.Write("<tr>" & chr(10))
			Response.Write("	<td class='formField' colspan='" & colSpan & "' align='center'>" & iconHtml & "&nbsp;" & msgText & "</td>" & chr(10))
			Response.Write("</tr>" & chr(10))
		end if
	end function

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
	
	function getCountryName(countryCode)
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getCountryName = ""' default
		if isNumeric(countryCode) and countryCode <> "" then
			rsDBfunction.open "SELECT countries.country FROM countries WHERE countryCode=" & countryCode,recordsConn,0,1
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
			
			SQL = "SELECT states.stateName, states.stateAbbr FROM states ORDER BY stateName"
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
	
	sub showCountries(subFieldName, subValue) ' 1/16/2006
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
	'	if isNull(subValue) then subValue = ""
		if isNull(subValue) then subValue = application("domesticShipCode")
		subValue = lCase(subValue)
		
		if application("shipInternational") then ' show country drop down menu
			Response.Write("<select class='editFormSelectFieldFormat' name='" & subFieldName & "'>" & chr(10))
			Response.Write("<option value=''>- Select a country</option>" & chr(10))
			Response.Write("<option value='840'>United States of America</option>" & chr(10))
		
			SQL = "SELECT countries.countryCode, countries.country FROM countries ORDER BY country"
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
	
	function getAccountName(accountID) ' 1/30/6
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getAccountName = ""
		if accountID <> "" and isNumeric(accountID) then
			rsDBfunction.Open "SELECT account.firstName, account.lastName FROM account WHERE ID=" & accountID, recordsConn, 1,1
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
			if not rsDBfunction("activeRecord") then getAccountNameText = "<strike>" & getAccountNameText & "</strike>"
	
			rsDBfunction.Close
		end if
		set rsDBfunction = nothing
	end function
		
	function getComments(subID) ' used on _edit pages
		getComments = null
		if not isNull(subID) and subID <> "" then
			rsDB.Open "SELECT commentOnly.comments FROM commentOnly WHERE orderID=" & subID, recordsConn, 0,1
			if not rsDB.BOF and not rsDB.EOF then getComments = rsDB("comments")
			rsDB.close
		end if
	end function
		
	function getAccountNotes(subID) ' used on _edit pages
		getAccountNotes = null
		if not isNull(subID) and subID <> "" then
			rsDB.Open "SELECT accountNoteOnly.accountNotes FROM accountNoteOnly WHERE ID=" & subID, recordsConn, 0,1
			if not rsDB.BOF and not rsDB.EOF then getAccountNotes = rsDB("accountNotes")
			rsDB.close
		end if
	end function
		
	function getfpInfo(subID) ' used on _edit pages
		getfpInfo = null
		if not isNull(subID) and subID <> "" then
			rsDB.Open "select fpInfo from fpinfoonly where ID=" & subID, recordsConn, 0,1
			if not rsDB.BOF and not rsDB.EOF then getfpInfo = rsDB("fpInfo")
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
			
			SQL = "SELECT shipping.shipMethodID, shipping.shipMethod, shipping.displayMethod FROM shipping WHERE activeRecord=true ORDER BY shipOrder;"'  get all ship methods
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
		rsDBfunction.Open "SELECT info.ID FROM info WHERE groupCode=" & subGroupCode, logConn,1,1
		getMemberIDfromGroupCode = 0
		if not rsDBfunction.BOF and not rsDBfunction.EOF then ' record(s) found
			getMemberIDfromGroupCode = rsDBfunction("ID")
		end if
		rsDBfunction.close
		set rsDBfunction = nothing
	end function
	
	function getGroupCodefromMemberID(subID) ' subID = group leader ID
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		rsDBfunction.Open "SELECT info.groupCode FROM info WHERE ID=" & subID & " ORDER BY dateClosed ASC, groupCode DESC", logConn,1,1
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
				rsDBfunction.Open "SELECT orderTypes.orderTypeID, orderTypes.orderType FROM orderTypes WHERE orderTypeID > 0 ORDER BY orderTypeID", recordsConn, 0,1
				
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
				rsDBfunction.Open "SELECT orderTypes.orderType FROM orderTypes WHERE orderTypeID=" & subID, recordsConn, 0,1
				if not rsDBfunction.BOF and not rsDBfunction.EOF then getOrderType = rsDBfunction("orderType")
				rsDBfunction.Close
				
		end select
		
		if isNull(getOrderType) then getOrderType = ""
	end function
		
	function getAdminName(subAdminID)
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getAdminName = "Name Not Available" ' default
		if isNumeric(subAdminID) and subAdminID <> "" then
			rsDBfunction.open "SELECT users.firstName, users.lastName FROM users WHERE ID=" & subAdminID, adminConn,0,1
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
			rsDBfunction.open "SELECT info.groupName FROM info WHERE groupCode=" & subGroupCode, logConn,0,1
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
		
		rsDBfunction.open "SELECT info.logID FROM info WHERE groupTypeID=2 AND groupCode=" & subGroupCode, logConn,0,1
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
				
				case else ' both
					subSqlWhere = ""
					
			end select
		
			subSQL = "SELECT COUNT(contact.ID) AS recordsInGroup FROM contact INNER JOIN demog ON contact.ID=demog.ID WHERE (lblVersion='13EM' OR lblVersion='13EF') AND activeRecord=true AND groupCode=" & subGroupCode
			subSQL = subSQL & subSqlWhere	
'			Response.Write("<br>subSQL=" & subSQL)
		
			rsDBfunction.open subSQL, instConn,0,1
			if not rsDBfunction.eof then
				getEvaluatorCount = rsDBfunction("recordsInGroup")
				if getEvaluatorCount = "" or isNull(getEvaluatorCount) then getEvaluatorCount = 0
			end if		
			rsDBfunction.close
			
		end if
		
		set rsDBfunction = nothing
	end function

'	+++++	Used to return the number of evaluator records in a date period
	function getPeriodEvaluatorCount(startDate, endDate, groupCodeStart, groupCodeEnd, deActivated, noActiveRecord, groupList)
		'Returns: 0+ 360 evaluators
		getPeriodEvaluatorCount = 0 ' default 360 evaluator count
		if isNull(startDate) or startDate = "" then startDate="1/1/1980" else startDate=cstr(startDate)
		if isNull(endDate) or endDate = "" then endDate="1/1/2099" else endDate=cstr(endDate)
		if isNull(deActivated) or deActivated = "" or deActivated <> 1 then deActivated=0
		if isNull(noActiveRecord) or noActiveRecord = "" or noActiveRecord <> 1 then noActiveRecord=0
		if isNull(groupCodeStart) or groupCodeStart = "" then groupCode = 0
		if isNull(groupCodeEnd) or groupCodeEnd = "" then groupCodeEnd = 99999
		
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		
		subSQL = "SELECT COUNT(contact.ID) as count360 FROM contact INNER JOIN demog ON contact.ID=demog.ID WHERE (lblVersion='13EM' OR lblVersion='13EF') "
		if noActiveRecord = 0 then
			if deActivated=0 then
				subSQL = subSQL & " AND activeRecord=true"
			else
				subSQL = subSQL & " AND activeRecord=false"
			end if
		end if
		subSQL = subSQL & " AND groupCode > " & groupCodeStart & " AND groupCode < " & groupCodeEnd
		if deActivated=0 then
			subSQL = subSQL & " AND (dateAdded >= #" & startDate & "# and dateAdded <= #" & endDate & "#)"
		else
			subSQL = subSQL & " AND (dateDeleted >= #" & startDate & "# and dateDeleted <= #" & endDate & "#)"
		end if
		groupList = replace(groupList,";",",")
		subSQL = subSQL & " AND groupCode in (" & groupList & ")"
		rsDBfunction.open subSQL, instConn,0,1
		getPeriodEvaluatorCount = rsDBfunction("count360")
		rsDBfunction.close
		set rsDBfunction = nothing
	end function
%>