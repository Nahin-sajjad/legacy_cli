<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	version 8.0 5/14/2004, 2/5/2007 (email confirmation added)
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 3/12/2003 : race category split to allow multi select
'	New fields added:
'		race1 : 33
'		race2 : 34
'		race3 : 35
'		race4 : 36
'		race5 : 37
'		race6 : 38

'	revised 8/1/2003 : q17 'Level within work organization' is now q15, after q14 'if employeed, years at present occupation'

'	revised 8/1/2003 to use foreign language version
'	New fields added:
'		currentCitizen : 39
'		citizenship_text : 40
'		degree_field_text : 41
'		MAJOR2_text : 42

'	revised 10/28/6 : OASI will now also display all demog questions like the ASI

'	revised 10/9/2010
'	new fields added: newrace, newrace1-newrace20 to replace race, race1-race6

	Response.Buffer = True
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

	'*** LinkedIn Update ***
	Dim lnkdinStartingURL, lnkdinLogoutURL
	lnkdinStartingURL = "/instruments/job_seeker_offer.asp"
	lnkdinLogoutURL = "/instruments/login_inventory_linkedin.asp?task=logout&emsg="
	'*** End LinkedIn Extras ***

	dim p_uid, sql, rsDBL
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Process: Invalid credentials") 'error return for LinkedIn
		else
			Response.Redirect("inventory_iderr.asp")
		end if
	end if
	
	'preserve section1OK and section2OK
	sql = "select section1OK, section2OK from instruments.userinvtmp where p_id='" & p_uid & "'"
	set rsDBL = Server.CreateObject("ADODB.Recordset")
	rsDBL.Open sql,instConn,1,3
	if not rsDBL.BOF and not rsDBL.EOF then
		session("section1OK") = CBool(rsDBL("section1OK"))
		session("section2OK") = CBool(rsDBL("section2OK"))
		rsDBL.close
	end if
	set rsDBL = nothing

	if not session("asiAllowed") and not session("oasiAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Process: Invalid inventory credentials") 'error return for LinkedIn
		else
			Response.Redirect("login_inventory.asp?task=logout")
		end if
	end if
	if not session("section1OK") or not session("section2OK") then
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Process: Section 1 or 2 not completed") 'error return for LinkedIn
		else
			Response.Redirect("info.asp?task=error")
		end if
	end if

	'check if no section 3
	dim skipSect3: skipSect3="n"
	if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
		skipSect3="y"
	else
		if not isNull(session("groupCode")) and isNumeric(session("groupCode")) then
			set rsDBns = Server.CreateObject("ADODB.Recordset")
			SQL = "SELECT infoInfo.skipSect3 FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE info.groupCode=" & session("groupCode")
			rsDBns.Open SQL, logConn,0,1
			if not rsDBns.BOF and not rsDBns.EOF then 'record found
				skipSect3=rsDBns("skipSect3") & ""
				rsDBns.Close
				set rsDBns = Nothing
			end if
		end if
	end if
	if skipSect3="y" then skipSect3=true else skipSect3=false

	'check if already processed section 3
	dim instLinkedinEmail, needfiledata, rsDBLI
	dim contactID, demogID, inventory_valuesID, userInfoID
	needfiledata = "0": contactID = 0: demogID = 0: inventory_valuesID = 0: userInfoID = 0
	set rsDBLI = Server.CreateObject("ADODB.Recordset")
	if invTmpInstrumentsTaken() then
		call saveTmpInstrumentsData() 'save the session variables
		'*** LinkedIn Update ***
		instLinkedinEmail = session("instLinkedinEmail") & ""
		if instLinkedinEmail <> "" and session("instLinkedinLName") <> "" then
			SQL = "select id from instruments.contact where groupcode=" & session("groupCode") & " and email='" & instLinkedinEmail & "'"
			rsDBLI.Open SQL, instConn,0,1
			if not rsDBLI.BOF and not rsDBLI.EOF then 'record found, check rest of tables
				contactID = rsDBLI("id")
				rsDBLI.Close
				SQL = "select id from instruments.demog where id = " & contactID
				rsDBLI.Open SQL, instConn,0,1
				if not rsDBLI.BOF and not rsDBLI.EOF then 'record found, check rest of tables
					demogID = rsDBLI("id")
					rsDBLI.Close
					SQL = "select id from instruments.inventory_values  where id = " & contactID
					rsDBLI.Open SQL, instConn,0,1
					if not rsDBLI.BOF and not rsDBLI.EOF then 'record found, check rest of tables
						inventory_valuesID = rsDBLI("id")
						rsDBLI.Close
						SQL = "select id from instruments.userInfo where id = " & contactID
						rsDBLI.Open SQL, instConn,0,1
						if not rsDBLI.BOF and not rsDBLI.EOF then 'record found, check rest of tables
							userInfoID = rsDBLI("id")
							rsDBLI.Close
							SQL = "select p_id from instruments.userInvTmp where p_id='" & instLinkedinEmail & "_" & session("groupCode") & "_13R'"
							rsDBLI.Open SQL, instConn,0,1
							if not rsDBLI.BOF and not rsDBLI.EOF then 'record not found
								rsDBLI.Close
							else
								needfiledata = "1" 'get data and update tables
							end if
						else
							needfiledata = "1" 'get data and update tables
						end if
					else
						needfiledata = "1" 'get data and update tables
					end if
				else
					needfiledata = "1" 'get data and update tables
				end if
			else
				needfiledata = "1" 'get data and update tables
			end if
			'response.write "<br>process - inventory completed"
			if needfiledata = "0" then Response.Redirect(lnkdinLogoutURL & "&qmsg=Inventory completed.") 'return for LinkedIn completion
		else
			Response.Redirect("confirm.asp")
		end if
	end if
	set rsDBLI = Nothing


	Session.Timeout = 60 ' reset
%>
		
	<!--#include virtual='/ssi/dbconn.asp'-->
		
	<!--#include virtual='/ssi/functions_formatting.asp'-->
		
	<!--#include virtual='/ssi/asi_record_display.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

<%	
'	+++++	Define page vars
	frameName = "process"

	emailTableWidth = 590 ' allow 5 px for each side frame
	emailColSpan = 2
	
	pageTitle = "Inventory Submission Confirmation"
	
	session("invTime") = Now()

	dim demog(69,2)' form and database field names
	'if not skipSect3 then
		if session("groupTypeID") = 2 and (session("focalPerson")=1 or session("aspfocalPerson")=1) then 'this is a focal person
			demog(1,0) = "fsex"
			demog(2,0) = "age"
		else
			demog(1,0) = "sex"
			demog(2,0) = "age"
		end if
		demog(3,0) = "citizenship"
		demog(4,0) = "race"
		demog(5,0) = "marital_status"
		demog(6,0) = "children"
	'else
	'	for aa=1 to 6
	'		demog(aa,0) = ""
	'	next
	'end if
	demog(7,0) = "completed_education"
	demog(8,0) = "highest_degree"
	demog(9,0) = "other_degree"
	demog(10,0) = "degree_field"
	demog(11,0) = "student_status"
	demog(12,0) = "work_history"
	demog(13,0) = "part_time"
	demog(14,0) = "full_time"
	demog(15,0) = "employed_full_time"
	demog(16,0) = "retired"
	demog(17,0) = "employed_part_time"
	demog(18,0) = "homemaker_part_time"
	demog(19,0) = "unemployed"
	demog(20,0) = "homemaker_full_time"
	demog(21,0) = "volunteer"
	demog(22,0) = "level_within_work"
	demog(23,0) = "other_level"
	demog(24,0) = "years_at_present"
	demog(25,0) = "current_occupation_text"
	demog(26,0) = "current_job_title"
	demog(27,0) = "employer_type"
	demog(28,0) = "other_employer"
	demog(29,0) = "employers_field_text"
	demog(30,0) = "current_occupation" '  soc code - added 3/23/1
	demog(31,0) = "naicsCode" '  naics code - updated 4/28/1
	demog(32,0) = "MAJOR2" ' added 8/13/1
'					"employers_field" ' SIC code - not used 4/28/1
	demog(33,0) = "race1" ' added 3/12/2003 : race category split to allow multi select
	demog(34,0) = "race2"
	demog(35,0) = "race3"
	demog(36,0) = "race4"
	demog(37,0) = "race5"
	demog(38,0) = "race6"
	demog(39,0) = "currentCitizen" ' extra fields for foreign version
	demog(40,0) = "citizenship_text"
	demog(41,0) = "degree_field_text"
	demog(42,0) = "MAJOR2_text"	'was end of array until new enthnicity fields added 10/9/2010
	demog(43,0) = "newrace1"	'added 10/9/2010 to replace race1-6 fields with 2010 census race/ethnicity fields 1-20
	demog(44,0) = "newrace2"
	demog(45,0) = "newrace3"
	demog(46,0) = "newrace4"
	demog(47,0) = "newrace5"
	demog(48,0) = "newrace6"
	demog(49,0) = "newrace7"
	demog(50,0) = "newrace8"
	demog(51,0) = "newrace9"
	demog(52,0) = "newrace10"
	demog(53,0) = "newrace11"
	demog(54,0) = "newrace12"
	demog(55,0) = "newrace13"
	demog(56,0) = "newrace14"
	demog(57,0) = "newrace15"
	demog(58,0) = "newrace16"
	demog(59,0) = "newrace17"
	demog(60,0) = "newrace18"
	demog(61,0) = "newrace19"
	demog(62,0) = "newrace20"
	demog(63,0) = "newrace"
	demog(64,0) = "levelWithinUM"
	demog(65,0) = "levelWithinMM"
	demog(66,0) = "levelWithinFLS"
	demog(67,0) = "levelWithinPNS"
	demog(68,0) = "levelWithinSC"
	demog(69,0) = "levelWithinOther"
	
	demog(1,2) = 1' database field codes: 0=drop down, 1=numeric, >1 = length , b = t/f
	demog(2,2) = 1
	demog(3,2) = 0
	demog(4,2) = 0
	demog(5,2) = 0
	demog(6,2) = 1' special case
	demog(7,2) = 0
	demog(8,2) = 1
	demog(9,2) = 40
	demog(10,2) = 0
	demog(11,2) = 0
	demog(12,2) = 1
	demog(13,2) = 1
	demog(14,2) = 1
	demog(15,2) = 1
	demog(16,2) = 1
	demog(17,2) = 1
	demog(18,2) = 1
	demog(19,2) = 1
	demog(20,2) = 1
	demog(21,2) = 1
	demog(22,2) = 1
	demog(23,2) = 40
	demog(24,2) = 1
	demog(25,2) = 50
	demog(26,2) = 50
	demog(27,2) = 1
	demog(28,2) = 40
	demog(29,2) = 50
	demog(30,2) = 1' current_occupation - soc code
	demog(31,2) = 1' naicsCode - 
	demog(32,2) = 0
	demog(33,2) = "b1" ' new race fields added 3/12/2003; change types since being replaced 10/9/2010
	demog(34,2) = "b1"
	demog(35,2) = "b1"
	demog(36,2) = "b1"
	demog(37,2) = "b1"
	demog(38,2) = "b1"
	demog(39,2) = 1 ' "b" ' numeric then switch to t/f ' new fields for foreign language version 8/1/2003
	demog(40,2) = 40
	demog(41,2) = 40
	demog(42,2) = 50
	demog(43,2) = "b1"	'new census 2010 race/ethnicity fields 1-20
	demog(44,2) = "b1"
	demog(45,2) = "b1"
	demog(46,2) = "b1"
	demog(47,2) = "b1"
	demog(48,2) = "b1"
	demog(49,2) = "b1"
	demog(50,2) = "b1"
	demog(51,2) = "b1"
	demog(52,2) = "b1"
	demog(53,2) = "b1"
	demog(54,2) = "b1"
	demog(55,2) = "b1"
	demog(56,2) = "b1"
	demog(57,2) = "b1"
	demog(58,2) = "b1"
	demog(59,2) = "b1"
	demog(60,2) = "b1"
	demog(61,2) = "b1"
	demog(62,2) = "b1"
	demog(63,2) = 0
	demog(64,2) = "b1"
	demog(65,2) = "b1"
	demog(66,2) = "b1"
	demog(67,2) = "b1"
	demog(68,2) = "b1"
	demog(69,2) = "b1"
	
'		response.write("<br><b>age=" & request.form("age") & ", fage=" & request.form("fage") & "</b>")
'		response.write("<br>&nbsp;<br>")
	for c = 1 to 63' get and validate form fields, including new ethnicity fields (10/9/2010)
		demog(c,1) = validateField(c) ' function
'		response.write("<br><b>c=" & c & ", " & demog(c,0) & " = " & demog(c,1) & " -- " & validateField(c) & "</b>")
	next
	for c=64 to 69
		demog(c,1)=False
	next
	select case demog(22,1)
		case 1: demog(64,1)=True
		case 3: demog(66,1)=True
		case 2: demog(65,1)=True
		case 4: demog(67,1)=True
		case 7: demog(68,1)=True
		case 8: demog(69,1)=True
	end select
	
'	+++++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++++	Validate foreign language section3	+++++++++
	vCode = "v0"' default - no errors 
	if session("language") <> "usa" then
		
		if isNull(demog(29,1)) then vCode = "18v"' employers_field_text
		if isNull(demog(26,1)) then vCode = "17v"' current_job_title
		if isNull(demog(25,1)) then vCode = "16v"' current_occupation_text
		
		if demog(27,1) = "7" and isNull(demog(28,1)) then vCode = "15v2" ' other_employer
		if isNull(demog(27,1)) then vCode = "15v" ' employer_type
		
		if isNull(demog(24,1)) then vCode = "14v"' years_at_present
		if demog(22,1) = "8" and isNull(demog(23,1)) then vCode = "13v2" ' other_level
		if isNull(demog(22,1)) and isNull(demog(23,1)) then vCode = "13v" ' other_level
		'if isNull(demog(22,1)) then vCode = "13v" ' level_within_work
		
'		if session("lblVersion") = "13R" then
			if isNull(demog(21,1)) then vCode = "12v7" ' volunteer
			if isNull(demog(20,1)) then vCode = "12v6" ' homemaker_full_time
			if isNull(demog(18,1)) then vCode = "12v5" ' homemaker_part_time
			if isNull(demog(16,1)) then vCode = "12v4" ' retired
			if isNull(demog(19,1)) then vCode = "12v3" ' unemployed
			if isNull(demog(17,1)) then vCode = "12v2" ' employed_part_time
			if isNull(demog(15,1)) then vCode = "12v" ' employed_full_time
			
			if demog(12,1) = "2" and isNull(demog(14,1)) then vCode = "11v3" ' full_time
			if demog(12,1) = "2" and isNull(demog(13,1)) then vCode = "11v2" ' part_time
			if isNull(demog(12,1)) then vCode = "11v" ' work_history
			
			if isNull(demog(11,1)) then vCode = "10v" ' student_status
			
'			if isNull(demog(42,1)) then vCode = "9v2" ' MAJOR2_text
			if isNull(demog(41,1)) then vCode = "9v" ' degree_field_text
'		end if
		
		if demog(8,1) = "7" and isNull(demog(9,1)) then vCode = "8v2" ' other_degree
		if isNull(demog(8,1)) and isNull(demog(9,1)) then vCode = "8v" ' other_degree
		'if isNull(demog(8,1)) then vCode = "8v" ' highest_degree
		
		if isNull(demog(7,1)) then vCode = "7v" ' completed_education

		if not skipSect3 then
		'	if session("lblVersion") = "13R" then
				if isNull(demog(6,1)) then vCode = "6v" ' children
				if isNull(demog(5,1)) then vCode = "5v" ' marital_status
		'	end if
			'end if
			
			if demog(33,1) = "True" or demog(32,1) = "True" or demog(35,1) = "True" or demog(36,1) = "True" or demog(37,1) = "True" or demog(38,1) = "True" or demog(43,1) = "True" or demog(44,1) = "True" or demog(45,1) = "True" or demog(46,1) = "True" or demog(47,1) = "True" or demog(48,1) = "True" or demog(49,1) = "True" or demog(50,1) = "True" or demog(51,1) = "True" or demog(52,1) = "True" or demog(53,1) = "True" or demog(54,1) = "True" or demog(55,1) = "True" or demog(56,1) = "True" or demog(57,1) = "True" or demog(58,1) = "True" or demog(59,1) = "True" or demog(60,1) = "True" or demog(61,1) = "True" or demog(62,1) = "True" or demog(63,1) = "True" then vOK = true else vCode = "4v" 'race
			
		'	if demog(39,1) = "False" and isNull(demog(40,1)) then vCode = "3v2" 'citizenship
		'	if demog(39,1) = "True" or demog(39,1) = "False" then vOK = true else vCode = "3v" 'citizenship
			if demog(39,1) = "1" and isNull(demog(40,1)) then vCode = "3v2" 'citizenship
			if demog(39,1) = "1" or demog(39,1) = "2" then vOK = true else vCode = "3v" 'citizenship
			
			'if not skipSect3 then
			if isNumeric(demog(2,1)) then' age
				if demog(2,1) < 10 or demog(2,1) > 99 then vCode = "2v"
				else
					vCode = "2v"
			end if
			
			' added option 3 for nonbinary 01172020
			if demog(1,1) = "1" or demog(1,1) = "2" or demog(1,1) = "3" then vOK = true else vCode = "1v" 'sex
		end if
		
'		is the form filled out properly?
		if vCode <> "v0" then' error
			formFields = ""
			for c = 1 to 63' use extra fields for foreign version; add new ethnicity fields 10/9/2010
				formFields = formFields & demog(c,1) & "," ' use validated variable 'Request.Form( demog(c,0) ) & ","
			next
			formFields = left(formFields,len(formFields)-1)' remove last comma
			formFields = "x," & formFields ' add extra field to use zero position in array
			
			imgOpen = "<img src='images/" & session("language")
			imgClose = ".gif' border='0'>"
			
			dim vText(2)
			vText(1) = imgOpen & "/section3_vText1" & imgClose
			vText(2) = imgOpen & "/section3_vText2" & imgClose

'			there was an error.  Create a html form to post back to section3_foreign.asp
'			to auto-fill in answered questions
%>
			<html>
			<head>

			<link rel="stylesheet" href="../styles.css" type="text/css">
			
			</head>

			<body background="../images/background.gif" onLoad='document.validateForm.submit();'><!---->
			
			<noscript>
				<!--#include virtual='/ssi/banner.asp'-->
				<p align='center' class='fontHeading'><%=vText(1)%><br>&nbsp;</p>
			</noscript>
			
			<!--<form method='post' action='section3_foreign.asp?vCode=<%=vCode%>' name='validateForm'>-->
			<form method='post' action='section3.asp?vCode=<%=vCode%>' name='validateForm'>
				<input type='hidden' name='formFields' value='<%=formFields%>'>
			</form>
			
			<noscript>
				<div align='center'><a href='javascript:document.validateForm.submit();'><%=vText(2)%></a></div>
			</noscript>
			
			</body>
			</html>
<%
		end if ' vCode <> "v0"
		
'		++++++++++++  set foreign language only specific fields
		demog(3,1) = null ' citizenship code
		demog(10,1) = null ' degree_field code
		demog(32,1) = null ' MAJOR2 code
		
	'	if demog(39,1) = "True" or demog(39,1) = "true" then ' current citizen checked
		if demog(39,1) = "2" then ' current citizen checked
			select case session("language")' citizenship
				case "thai"
					demog(3,1) = 754 ' was 565
				case "bulgarian"
					demog(3,1) = 100 ' was 85
				case else ' "english"
					demog(3,1) = 840 ' was 592
			end select
			
		end if
		
	end if ' session("language") <> "usa"

	if vCode = "v0" then ' no errors
'		+++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++ test for correct data from all 3 sections +++++

		dim eCode(4)
		timeOutText = "Although the L-BL Achieving Styles Inventory can usually be completed in approximately ten minutes, 60 minutes are allowed for you to complete each section.  If you started the inventory and took a long break, that could explain the error."
		
		if session("invFirstName") = "" then
			anError = true
			eCode(1) = "The data from section 1 has been lost.<br>" & timeOutText
		end if
		
'		session("section2") = "123123123123"
		
		if len (session("section2")) <> 45 then
			anError = true
			if session("section2") = "" then
				eCode(2) = "The data needed to process this inventory has been lost. (section2 = '')<br>" & timeOutText
				else
					eCode(2) = "There is an error with the data from section 2. (section2 = " & session("section2") & ")"
			end if
		end if
		
		if not isNumeric(session("section2")) then
			anError = true
			eCode(3) = "The data from section 2 is non-numeric. (section2 = " & session("section2") & ")"
		end if

		set rsDBdc = Server.CreateObject("ADODB.Recordset")
		SQL = "SELECT info.dateClosed FROM log.info WHERE groupCode = " & session("groupCode") & " AND dateClosed is NULL"
		rsDBdc.Open SQL, logConn,0,1
		if rsDBdc.EOF and rsDBdc.BOF then ' no match found
			anError = true
			eCode(4) = "This group was closed before you could finish taking the Assessment. Please contact your group leader for further assistance."
		end if
		rsDBdc.close
		set rsDBdc = nothing


'		anError = true' for testing
		
		if not anError then ' no errors 
'		find the time it took a user to take the ASI
			if session("lblStart") = 0 or session("lblStart") = "" then
				minTotal = 99
				else
					secondsStart = session("lblStart")
					secondsEnd = Timer()
					if secondsEnd < secondsStart then ' user worked thru midnight
						minTotal = (86400 - secondsStart) + secondsEnd
						else
							minTotal = (secondsEnd-secondsStart)
					end if
					minTotal = int( minTotal / 60 )
			end if
		
			Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object

'			+++++++++++++++++++++++++++++++++++++++++++++++++++++
'			+++++++++ save contact data to the database +++++++++

'			Country codes: Used in i/process.asp, asset/asset_finish.asp
			select case session("language")
				case "thai"
					ASIlanguage = 764
				case "bulgarian"
					ASIlanguage = 100
				case "chinese"
					ASIlanguage = 156
				case "dutch"
					ASIlanguage = 528
				case "korean"
					ASIlanguage = 410
				case else
					ASIlanguage = 840 ' USA
			end select

			rsDB.CursorLocation = 3
			rsDB.Open "instruments.contact", instConn, 1, 3
			if contactID = 0 then
				rsDB.AddNew
				
				rsDB("dateAdded") = setDateTimeForTSQL()
				rsDB("dateUpdated") = setDateTimeForTSQL()
				rsDB("activeRecord") = 1
					
				rsDB("personalPrivacy") = BoolToInt(checkNull(session("orderSaved"),"t/f")) ' personalPrivacy = session("orderSaved")
				
				rsDB("lblVersion") = checkNull(session("lblVersion"),10)
				session("groupCode") = checkNull(session("groupCode"),4)
				rsDB("groupCode") = checkNull(session("groupCode"),"num")
				
				rsDB("firstName") = ProtectSQL(checkNull(session("invFirstName"),50))
				rsDB("lastName") = ProtectSQL(checkNull(session("invLastName"),50))

				rsDB("email") = checkNull(session("invEmail"),50)
				rsDB("lblDate") = Date()
				rsDB("lblTime") = time24(Now())
				rsDB("lblLength") = minTotal
			'	rsDB("userAgent") = checkNull(Request.ServerVariables("HTTP_USER_AGENT"),50)
				rsDB("ASIlanguage") = checkNull(ASIlanguage,"int")
				
				rsDB("fpSupervisor") = checkNull(session("relToFocalPerson1"),"int")
				rsDB("fpPrevSupervisor") = checkNull(session("relToFocalPerson2"),"int")
				rsDB("fpPeer") = checkNull(session("relToFocalPerson3"),"int")
				rsDB("fpDirectRpt") = checkNull(session("relToFocalPerson4"),"int")
				rsDB("fpClient") = checkNull(session("relToFocalPerson5"),"int")
				
				rsDB.Update
				ID = rsDB("ID")' get ID # from autonumber field
			else
				ID = contactID
			end if
			rsDB.Close

'			+++++++++++ Update Assessment ID for LinkedIn  +++++++++++++	
			if session("instLinkedinEmail")&"" <> "" and session("instLinkedinLName")&"" <> "" then
				dim assessmentID, currDateTime, lndatevalue, lntimevalue, lnkemail, lnkgroup
				assessmentID = ID
				dtNow = Now()
				'Individual date components
				dd = Right("00" & Day(dtNow), 2)
				mm = Right("00" & Month(dtNow), 2)
				yy = Year(dtNow)
				hh = Right("00" & Hour(dtNow), 2)
				nn = Right("00" & Minute(dtNow), 2)
				ss = Right("00" & Second(dtNow), 2)
				'Build the date string in the format yyyy-mm-dd
				lndatevalue = yy & "-" & mm & "-" & dd
				'Build the time string in the format hh:mm:ss
				lntimevalue = hh & ":" & nn & ":" & ss
				'Concatenate both together to build the timestamp yyyy-mm-dd hh:mm:ss
				currDateTime = lndatevalue & " " & lntimevalue
				
				lnkemail = checkNull(session("invEmail"),50)&""
				lnkgroup = checkNull(session("groupCode"),"num")&""
				lnSQL = "SELECT * FROM linkedin.profiles WHERE email='" & lnkemail & "' and groupCode=" & lnkgroup
				rsDB.Open lnSQL,linkedinConn,1,3
			'	if showall = "1" then Response.Write "<br><b>SQL: </b><br>" & lnSQL
				if rsDB.BOF and rsDB.EOF then
					rsDB.Close
					rsDB.Open "profiles", linkedinConn, 1, 3
					rsDB.AddNew
					rsDB("dateAdded") = currDateTime
					rsDB("firstName") = checkNull(session("invFirstName"),50)&""
					rsDB("lastName") = checkNull(session("invLastName"),50)&""
					rsDB("email") = lnkemail
					rsDB("resumedat") = ""
					rsDB("groupCode") = lnkgroup
				'	SQL = "INSERT INTO profiles (firstName, lastName, email, resumedat, dateAdded, lastModified, assessmentID, groupCode) VALUES ('" & Trim(lnFirstName) & "','" & Trim(lnLastName) & "','" & lnEmailAddr & "','" & resumeDat & "','" & currDateTime & "','" & currDateTime & "','" & assessID & "'," & groupCode & ")"
				'	if showall = "1" then response.write "<br><b>New Item = </b>" & SQL
				else
				'	SQL = "UPDATE profiles SET firstName='" & Trim(lnFirstName) & "',lastName='" & Trim(lnLastName) & "',email='" & lnEmailAddr & "',resumedat='" & resumeDat & "',lastModified='" & currDateTime & "',assessmentID='" & assessID & "' WHERE email='" & lnEmailAddr & "' and groupCode=" & groupCode
				'	if showall = "1" then response.write "<br><b>Updating Item = </b>" & SQL
				end if
				rsDB("assessmentID") = assessmentID
				rsDB("lastModified") = currDateTime
				rsDB.Update
				rsDB.Close
			end if
			
'			+++++++++++++++++++++++++++++++++++++++++++++++++++++
'			++++ save inventory_values data to the database +++++
			rsDB.Open "select * from instruments.inventory_values", instConn, 1, 3
			if inventory_valuesID = 0 then
				rsDB.AddNew
				rsDB("ID") = Int(ID)
				for c = 1 to 45
					rsDB("q" & c ) = int(mid(session("section2"),c,1))
				next
				'on error resume next
				rsDB.Update
				'on error goto 0
			end if
			rsDB.Close

'			+++++++++++++++++++++++++++++++++++++++++++++++++++++
'			++++++++ save demographic data to the database ++++++
			rsDB.Open "instruments.demog", instConn, 1, 3
			if demogID = 0 then
				rsDB.AddNew
				rsDB("ID") = Int(ID)

				for c = 1 to 69	'handle new ethnicity fields 10/9/2010
					dbcol=demog(c,0)
					if demog(c,0)="fsex" then dbcol="sex"
					if demog(c,0)="fage" then dbcol="age"
					Set field=rsDB.fields(dbcol)
					'if (field.Type=16) AND (field.DefinedSize=1) then
						'rsDB(dbcol) = BoolToInt(demog(c,1)) ' fields validated already
					'else
						
						'rsDB(dbcol) = demog(c,1) ' fields validated already
					'End if				
					if 	demog(c,1) = "True" then demog(c,1) = 1
					if 	demog(c,1) = "False" then demog(c,1) = 0
						rsDB(dbcol) = demog(c,1) ' fields validated already
				next
				if session("groupTypeID") = 2 and (session("focalPerson")=1 or session("aspfocalPerson")=1) then
					rsDB("evalType") = 1 	'1=focal person; 0=evaluator
				else
					rsDB("evalType") = 0 	'1=focal person; 0=evaluator
				end if
				on error resume next
				rsDB.Update
				on error goto 0
			end if
			rsDB.Close
			
'			+++++++++++++++++++++++++++++++++++++++++++++++++++++
'			+++++++ save userInfo data to the database ++++++++++
			rsDB.Open "instruments.userInfo", instConn, 1, 3
			if userInfoID = 0 then
				rsDB.AddNew
				fillDefaultValueTinyInt(rsDB)
				rsDB("ID") = ID

				rsDB("address") = checkNull(session("invAddress"),50)
				rsDB("address2") = checkNull(session("invAddress2"),50)
				rsDB("city") = checkNull(session("invCity"),30)
				rsDB("state") = checkNull(session("invState"),30)
				rsDB("zip") = checkNull(session("invZip"),20)
				rsDB("country") = checkNull(session("invCountry"),"int")
				rsDB("phoneNum") = checkNull(session("invPhone"),30)
				rsDB("whoEntered") = "Self administered"
				rsDB("assetComposite") = 0
				
				sec2 = session("section2")
				dim style(9)' calculate 9 style scores and cum. mean
				style(1) = ( int(mid(sec2,1,1)) + int(mid(sec2,8,1)) + int(mid(sec2,17,1)) + int(mid(sec2,33,1)) + int(mid(sec2,43,1))) / 5.0
				style(2) = ( int(mid(sec2,4,1)) + int(mid(sec2,11,1)) + int(mid(sec2,14,1)) + int(mid(sec2,22,1)) + int(mid(sec2,37,1))) / 5.0
				style(3) = ( int(mid(sec2,7,1)) + int(mid(sec2,10,1)) + int(mid(sec2,21,1)) + int(mid(sec2,28,1)) + int(mid(sec2,38,1))) / 5.0
				style(4) = ( int(mid(sec2,6,1)) + int(mid(sec2,13,1)) + int(mid(sec2,27,1)) + int(mid(sec2,30,1)) + int(mid(sec2,39,1))) / 5.0
				style(5) = ( int(mid(sec2,2,1)) + int(mid(sec2,20,1)) + int(mid(sec2,26,1)) + int(mid(sec2,35,1)) + int(mid(sec2,40,1))) / 5.0
				style(6) = ( int(mid(sec2,5,1)) + int(mid(sec2,18,1)) + int(mid(sec2,25,1)) + int(mid(sec2,31,1)) + int(mid(sec2,44,1))) / 5.0
				style(7) = ( int(mid(sec2,9,1)) + int(mid(sec2,15,1)) + int(mid(sec2,24,1)) + int(mid(sec2,36,1)) + int(mid(sec2,45,1))) / 5.0
				style(8) = ( int(mid(sec2,3,1)) + int(mid(sec2,16,1)) + int(mid(sec2,23,1)) + int(mid(sec2,34,1)) + int(mid(sec2,41,1))) / 5.0
				style(9) = ( int(mid(sec2,12,1)) + int(mid(sec2,19,1)) + int(mid(sec2,29,1)) + int(mid(sec2,32,1)) + int(mid(sec2,42,1))) / 5.0

				for c = 1 to 9' save style scores to db
					rsDB("style" & c ) = Round(style(c),1)
					CM = CM + cdbl(style(c))' add all scores together to prepare cumulative mean		
				next
				rsDB("cMean") = Round((CM/9),1)' average (CM) of all 9 styles
				rsDB("invDateTimeCompleted") = setDateTimeForTSQL() 'inventory completed date
				session("style9") = rsDB("style9")
			
				Dim UserIPAddress, UserBrowser
				UserIPAddress = Request.ServerVariables("HTTP_X_FORWARDED_FOR")
				If UserIPAddress = "" Then
					UserIPAddress = Request.ServerVariables("REMOTE_ADDR")
				End If		
				UserBrowser = Left(Request.ServerVariables("HTTP_USER_AGENT"),254)
				rsDB("UserIPAddress") = UserIPAddress
				rsDB("browser") = UserBrowser
				'on error resume next
				rsDB.Update
				'on error goto 0
			end if
			rsDB.Close

	'		Save info to the database
			if session("groupTypeID") = 2 then
				rsDB.Open "SELECT info.* FROM log.info WHERE info.logID = " & session("logID"), logConn, 1, 3
				if not rsDB.BOF and not rsDB.EOF then
					if ( session("focalPerson") = 1 ) then 'this is a focal person
						rsDB("asi360Age") = request.form("age")
						rsDB.Update
						rsDB.Close
					else
						rsDB("asiAsp360Age") = request.form("age")
						rsDB.Update
						rsDB.Close
					end if
				end if
			end if

		
			session("asiID") = ID
			call saveTmpInstrumentsData() 'save the session variables		
			call updFinalTmpInstrumentsData(p_uid, false) 'save the final inventory values
'	response.write "<br><font color='orange'>p_uid=" & p_uid & ", id=" & id & ", invTmpInstrumentsTaken=" & invTmpInstrumentsTaken() & "</font>":response.end 'jwdel
'			session("section1OK") = false
'			session("section2OK") = false
'			session("section2") = ""
		
'			+++++	Recalculate the groups log count entries
			if isNumeric(checkNull(session("groupCode"),"num")) then
'				add nonbinary 01172020			
'				rsDB.Open "SELECT info.groupCode, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountN, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.aspAsiCount, infoInfo.aspAsiCountM, infoInfo.aspAsiCountF, infoInfo.aspAsiCountU, infoInfo.aspOasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount, infoinfo.asi360Count, infoinfo.asi360CountM, infoinfo.asi360CountF, infoinfo.asi360CountU, infoinfo.aspAsi360Count, infoinfo.aspAsi360CountM, infoinfo.aspAsi360CountF, infoinfo.aspAsi360CountU FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE groupCode=" & session("groupCode"), logConn,1,3
				rsDB.Open "SELECT info.groupCode, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountN, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount, infoInfo.aspAsiCount, infoInfo.aspAsiCountM, infoInfo.aspAsiCountF, infoInfo.aspAsiCountU, infoInfo.aspOasiCount, infoInfo.asi360Count, infoInfo.asi360CountM, infoInfo.asi360CountF, infoInfo.asi360CountU, infoInfo.aspAsi360Count, infoInfo.aspAsi360CountM, infoInfo.aspAsi360CountF, infoInfo.aspAsi360CountU FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE groupCode=" & session("groupCode"), logConn,1,3
				if not rsDB.EOF then call setCount(session("groupCode"),false) ' ../ssi/asi_record_display.asp
				rsDB.Close
			end if

			select case session("lblVersion")
				case "13EM","13EF"
					lblType = "Evaluator"
				case "13R"
					lblType = "ASI"
				case "13O"
					lblType = "OASI"
				case "13AEM","13AEF"
					lblType = "Aspirational Evaluator"
				case "13AR"
					lblType = "Aspirational ASI"
				case "13AO"
					lblType = "Aspirational OASI"
				case "13TA"
					lblType = "Asset-T"
				case "13PA"
					lblType = "Asset-P"
				case "13A"
					lblType = "ASSET"
				case else
					lblType = "Error"
			end select
				
'			+++++	Create email body for participant confirmation email
			userEmailTitle = "<b>Group " & session("groupCode") & " " & lblType & " " & pageTitle & " </b>"
			userEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
			userEmailTitleHtml = userEmailTitleHtml & "  <td colspan='" & emailColSpan & "'>" & userEmailTitle & "<br>&nbsp;</td>" & chr(10)
			userEmailTitleHtml = userEmailTitleHtml & "</tr>" & chr(10)
'			userEmailTitleHtml = userEmailTitleHtml & getBlockDivHtml(emailTableWidth,emailColSpan)

			userConfirmText = session("invFirstName") & " " & session("invLastName") & ",<br>&nbsp;<br>Your Inventory has been received by the Connective Leadership Institute."
			if session("resultsAccess") then ' access granted to get instant feedback
				userConfirmText = userConfirmText & "<br>&nbsp;<br>Here are instructions and login information needed to view the results of your Inventory online."
				userConfirmText = userConfirmText & "<br>&nbsp;<br>Please <a href='https://assess.connectiveleadership.com/instruments/login_inventory.asp?passLevel=results' class='linkMed'>visit the Connective Leadership Institute website</a> and enter your ASI ID# and Last Name."
				userConfirmText = userConfirmText & "<br>&nbsp;<br>ASI ID#: " & ID
				userConfirmText = userConfirmText & "<br>Last Name: " & session("invLastName")
				userConfirmText = userConfirmText & "<br>&nbsp;<br>The polar graph and narrative text will display.  You may return to the CLI website and view your results at any time.  To print the results, use the 'Print' features from your browsers File > Print menu."
			end if			
			userConfirmText = userConfirmText & "<br>&nbsp;<br>If you have any questions, please feel free to contact us."
			userConfirmText = userConfirmText & "<br>&nbsp;<br><b>CLI Group Development</b>"
			userConfirmText = "<tr><td colspan='" & emailColSpan & "'>" & userConfirmText & "</td></tr>" & chr(10)
			
'			+++++	Assemble page to email
			userConfirmTextHtml = userConfirmText & getAddressBlock() ' & getBlockDivHtml(emailTableWidth,emailColSpan)
'			Response.Write ( userConfirmTextHtml )
'			Response.Write ( getBlockHtmlOpenTable(emailTableWidth,"fontMed") & userEmailTitleHtml & userConfirmTextHtml & getBlockHtmlCloseTable() )
			userEmailSubject = Application("companyInitials") & " group " & session("groupCode") & " " & lblType & " " & pageTitle
			userEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & userEmailTitleHtml & userConfirmTextHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()

'			+++++	Send confirmation email to participant
			if not isNull(parseEmail(session("invEmail"))) then ' participant gave their email address
				call sendEmail(session("invEmail"),Application("mainEmail"),userEmailSubject,userEmailMessage,0) ' ssi/functions_formatting
				else ' no email address entered in section 1, cannot email
					
			end if

'			+++++	Email copy to the site admin
'			call sendEmail(application("adminEmail"),makeValidEmail(session("invEmail")),userEmailSubject,userEmailMessage,0) ' ssi/functions_formatting

'			+++++	Prepare information for group leader email
'			+++++	Get group Leader info
			set rsDB = Server.CreateObject("ADODB.Recordset")
			SQL = "SELECT account.firstName, account.lastName, account.email, groupInfo.acceptSubs FROM records.account LEFT JOIN records.groupInfo ON account.ID = groupInfo.ID WHERE account.ID=" & getMemberIDfromGroupCode(session("groupCode"))
			rsDB.Open SQL, recordsConn, 1,1
			if not rsDB.BOF and not rsDB.EOF then ' no records found
				leaderName = rsDB("lastName")
				if not isNull(rsDB("firstName")) and rsDB("firstName") <> "" then leaderName = rsDB("firstName") & " " & leaderName
				leaderEmail = parseEmail(rsDB("email"))
'				acceptSubs = checkNull(rsDB("acceptSubs"),"t/f")  'removed on 3/24/2016 by MC
				acceptSubs = rsDB("acceptSubs")
			end if
			rsDB.Close
			
'			+++++	Get record count , log info, and userPrivacy for the group
			userPrivacy = true ' is this group leader allowed to view this groups personal data?
			if session("groupCode") = "" or isNull(session("groupCode")) then session("groupCode") = 0
			SQL = "SELECT info.userPrivacy, info.asiAllowed, info.oasiAllowed, info.aspAsiAllowed, info.aspOasiAllowed, info.assetAllowed, info.assetTaskAllowed, info.assetPosAllowed, info.resultsAccess, infoInfo.asiCount, infoInfo.oasiCount, infoInfo.aspAsiCount, infoInfo.aspOasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount FROM log.info INNER JOIN log.infoInfo ON info.logID=infoInfo.logID WHERE groupCode=" & session("groupCode")
			rsDB.Open SQL, logConn, 0,1
			if not rsDB.BOF and not rsDB.EOF then ' no records found
				asiAllowed = rsDB("asiAllowed") ' a group username / password will allow inventory access
				oasiAllowed = rsDB("oasiAllowed") ' a group username / password will allow inventory access
				assetAllowed = rsDB("assetAllowed") ' a group username / password will allow inventory access
				assetTaskAllowed = rsDB("assetTaskAllowed") ' a group username / password will allow inventory access
				assetPosAllowed = rsDB("assetPosAllowed") ' a group username / password will allow inventory access
				aspAsiAllowed = rsDB("aspAsiAllowed") ' a group username / password will allow inventory access
				aspOasiAllowed = rsDB("aspOasiAllowed") ' a group username / password will allow inventory access
				resultsAccess = rsDB("resultsAccess") ' a user from this group can view and print their results
				
				asiCount = rsDB("asiCount")
				oasiCount = rsDB("oasiCount")
				assetCount = rsDB("assetCount")
				assetTaskCount = rsDB("assetTaskCount")
				assetPosCount = rsDB("assetPosCount")
				aspAsiCount = rsDB("aspAsiCount")
				aspOasiCount = rsDB("aspOasiCount")
				userPrivacy = checkNull(rsDB("userPrivacy"),"t/f")
			end if
			rsDB.Close
			
'			+++++	Get 360 focal group record count info
			evaluatorCount = getEvaluatorCount(session("groupCode"),0) ' functions_extras
'			-1 = not a 360 group, 0 = valid 360 feedback group; no evaluators, 1+ = evaluators on file
'			if not isNumeric(evaluatorCount) or evaluatorCount < 0 then evaluatorCount = 0
			aspEvalCount = getAspEvaluatorCount(groupCode,0) ' functions_extras
'			-1 = not a 360 group, 0 = valid 360 feedback group; no
'			if not isNumeric(aspEvalCount) or aspEvalCount < 0 then aspEvalCount = 0
					
'			+++++	Get record count info for the group
'			userPrivacy = true ' is this group leader allowed to view this groups personal data?
'			if session("groupCode") = "" or isNull(session("groupCode")) then session("groupCode") = 0
'			SQL = "SELECT info.userPrivacy FROM info WHERE groupCode=" & session("groupCode")
'			rsDB.Open SQL, logConn, 0,1
'			if not rsDB.BOF and not rsDB.EOF then ' no records found
'				userPrivacy = checkNull(rsDB("userPrivacy"),"t/f")
'			end if
'			rsDB.Close
		
'			+++++	Prepare email for group leader
'			if acceptSubs then ' the leader wants this email  'removed on 3/24/2016 by MC
			if acceptSubs = "1" then ' the leader wants this email				
				autoEmailTitle = "<b>Group " & session("groupCode") & " " & lblType & " Inventory submission</b><br>&nbsp;"
				autoEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
				autoEmailTitleHtml = autoEmailTitleHtml & "  <td colspan='" & emailColSpan & "'>" & autoEmailTitle & "</td>" & chr(10)
				autoEmailTitleHtml = autoEmailTitleHtml & "</tr>" & chr(10)
				
				autoEmailText = leaderName & ",<br>&nbsp;<br>An " & lblType & " Inventory from your group " & session("groupCode") & " has been received by the Connective Leadership Institute on " & now() & "."
'				Is this an inventory part of a 360 feedback group with no evaluators?
				'if evaluatorCount = 0 then autoEmailText = leaderName & ",<br>&nbsp;<br>The focal person from your group " & session("groupCode") & " has submitted the ASI Inventory on " & now() & ".<br>&nbsp;<br>Please advise the evaluator participants in the group that they should use the Inventory now."
				if session("groupTypeID") = 2 and (session("focalPerson")=1 or session("aspfocalPerson")=1) then autoEmailText = leaderName & ",<br>&nbsp;<br>The focal person from your group " & session("groupCode") & " has submitted the ASI Inventory on " & now() & "." ' & "<br>&nbsp;<br>Please advise the evaluator participants in the group that they should use the Inventory now."
				
				autoEmailContactText = ""
				if session("invFirstName") <> "" or session("invLastName") <> "" then
					autoEmailContactText = autoEmailContactText & "<br>&nbsp;<br>Participants name: " & session("invFirstName") & " " & session("invLastName")
					else
						autoEmailContactText = autoEmailContactText & "<br>&nbsp;<br>The participant did not submit their name."
				end if
				
				if session("invEmail") <> "" and not isNull(session("invEmail")) then
					autoEmailContactText = autoEmailContactText & "<br>Participants email address: " & session("invEmail")
				end if
				
'				Check privacy settinging for participant and group, keep info private if needed
				if session("orderSaved") or userPrivacy then autoEmailContactText = "<br>&nbsp;" ' reset contact info

'				Check personalPrivacy setting for participant, add message if needed
'				session("orderSaved") = personalPrivacy setting
				if session("orderSaved") then autoEmailContactText = autoEmailContactText & "<br>Participants name: The participant has requested that their personal contact information remain private from their group leader."
				
'				Check userPrivacy setting for group, add message if needed
				if userPrivacy then autoEmailContactText = autoEmailContactText & "<br>The personal contact information for participants in this entire group is kept private."

'				Add note if no email supplied by participant				
				if session("invEmail") = "" or isNull(session("invEmail")) then
					autoEmailContactText = autoEmailContactText & "<br>&nbsp;<br>The participant did not submit their email address."
				end if

'				Add autoEmailContactText to mail email text
				autoEmailText = autoEmailText & autoEmailContactText

'				Add group record count summary
				autoEmailSummaryText = "<br>&nbsp;<br>Group " & session("groupCode") & " participant counts:"
				if asiAllowed then autoEmailSummaryText = autoEmailSummaryText & "<br>Individual Inventories (ASI's): " & asiCount
				if oasiAllowed then autoEmailSummaryText = autoEmailSummaryText & "<br>Organizational Inventories (OASI's): " & oasiCount
				if aspAsiAllowed then autoEmailSummaryText = autoEmailSummaryText & "<br>A-Individual Inventories (ASI's): " & aspAsiCount
				if aspOasiAllowed then autoEmailSummaryText = autoEmailSummaryText & "<br>A-Organizational Inventories (OASI's): " & aspOasiCount
				if assetAllowed then autoEmailSummaryText = autoEmailSummaryText & "<br>Situational Inventories (ASSET's): " & assetCount
				if assetTaskAllowed then autoEmailSummaryText = autoEmailSummaryText & "<br>Situational Inventories (ASSET-T's): " & assetTaskCount
				if assetPosAllowed then autoEmailSummaryText = autoEmailSummaryText & "<br>Situational Inventories (ASSET's-P): " & assetPosCount
				if evaluatorCount > -1 then autoEmailSummaryText = autoEmailSummaryText & "<br>Evaluator Inventories (360&deg; ASI's): " & evaluatorCount
				if aspEvalCount > -1 then autoEmailSummaryText = autoEmailSummaryText & "<br>A-Evaluator Inventories (A-360&deg; ASI's): " & aspEvalCount
				if resultsAccess then
					autoEmailSummaryText = autoEmailSummaryText & "<br>&nbsp;<br>Participants in this group are allowed to view their results online."
					else ' results not allowed to be viewed by paricipant
						autoEmailSummaryText = autoEmailSummaryText & "<br>&nbsp;<br>Participants in this group <b>MAY NOT</b> view their results online."
				end if
				
				autoEmailText = autoEmailText & autoEmailSummaryText
				
				autoEmailText = autoEmailText & "<br>&nbsp;<br><b>CLI Group Development</b><br>&nbsp;<br>"
				autoEmailText = "<tr><td colspan='" & emailColSpan & "'>" & autoEmailText & "</td></tr>" & chr(10)
			
'				+++++	Assemble page to email to the group leader
				autoEmailSubject = Application("companyInitials") & " group " & session("groupCode") & " " & lblType & " Inventory submission"
				autoEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoEmailTitleHtml & autoEmailText & getBlockHtmlCloseTable() & getBlockHtmlFooter()
'				Response.Write ( autoEmailMessage )

'				+++++	Email copy to the group leader
				call sendEmail(leaderEmail,makeValidEmail(session("invEmail")),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'				+++++	Email copy to the site manager
'				call sendEmail(Application("mainEmail"),makeValidEmail(session("invEmail")),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'				+++++	Email copy to the site admin
'				call sendEmail(application("adminEmail"),makeValidEmail(session("invEmail")),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting

			end if
			
			set rsDB = nothing

'			+++++ Check for same existing first/last name in group and email admin if match exists
			set rsDB = Server.CreateObject("ADODB.Recordset")
			SQL = "SELECT groupCode, firstName, lastName, lblversion, ID FROM instruments.contact WHERE firstName = N'" & ProtectSQL(session("invFirstName")) & "' AND lastName = N'" & ProtectSQL(session("invLastName")) & "' AND groupCode = '" & session("groupCode") & "' AND lblversion = '" & session("lblVersion") & "' AND ID <> '" & ID & "'"
			rsDB.CursorLocation = 3
			rsDB.Open SQL, instConn, 1, 3
			if not rsDB.BOF and not rsDB.EOF then
	'			+++++	Create email body for participant confirmation email
				adminEmailTitle = "<b>ALERT -- Duplicate Name in Group " & session("groupCode") & " " & lblType & "</b>"
				adminEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
				adminEmailTitleHtml = adminEmailTitleHtml & "  <td colspan='" & emailColSpan & "'>" & adminEmailTitle & "<br>&nbsp;</td>" & chr(10)
				adminEmailTitleHtml = adminEmailTitleHtml & "</tr>" & chr(10)

				adminDuplicateText = "<p>A potential duplicate Assessment was just submitted within the same group. Please review the details below and contact the group leader, if necessary."
				adminDuplicateText = adminDuplicateText & "<br><br>Group Number: " & session("groupCode")
				adminDuplicateText = adminDuplicateText & "<br>Assessment Type: " & lblType
				adminDuplicateText = adminDuplicateText & "<br>First Name: <b>" & session("invFirstName") & "</b>"
				adminDuplicateText = adminDuplicateText & "<br>Last Name: <b>" & session("invLastName") &  "</b>"
				adminDuplicateText = "<tr><td colspan='" & emailColSpan & "'>" & adminDuplicateText & "</td></tr>" & chr(10)
				
	'			+++++	Assemble page to email
				adminDuplicateTextHtml = adminDuplicateText & getAddressBlock()
				adminEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & adminEmailMessage & adminDuplicateTextHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()

				call sendEmail(Application("mainEmail"),Application("mainEmail"),"ALERT -- Duplicate Name & " & lblType & " Found in Group: " & session("groupCode"),adminEmailMessage,0)
			end if

			set rsDB = nothing
'			+++++ END Check for same existing first/last name

			session("orderSaved") = false ' reset orderSaved variable used for personalPrivacy field

'			Use this stats tracker component to count inventory submissions
'			++++++++++++++++++++++++++++++++++++++++++++++++++++
'			+++++	stats web counter component
'			+++++	Field#2 counter
'			+++++	stats tracker ver 4.0 : 3/6/2006, 3/12/2007

'			statsPath = Server.MapPath("/_private/stats.mdb")
'			statsConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & statsPath & ";"

			set rsDB = Server.CreateObject("ADODB.Recordset")
			set rsDB2 = Server.CreateObject("ADODB.Recordset")

'			+++++++++++ Save stats request info to stats.mdb  +++++++++++++
			SQL = "SELECT stats.* FROM stats.stats WHERE ID=1"
			rsDB.CursorLocation = 3
			rsDB.Open SQL,statsConn,1,3
			if not rsDB.BOF and not rsDB.EOF then
				currentDate = rsDB("currentDate")
				rsDB("totalRecord2") = rsDB("totalRecord2") + 1
				rsDB.Update

				SQL = "SELECT * FROM stats.monthlyData WHERE statDate='" & year(currentDate) & "-" & month(currentDate) & "-01'"
				rsDB2.Open SQL,statsConn,1,3
				if not rsDB2.BOF and not rsDB2.EOF then
					record2 = rsDB2("record2")
					if not isNumeric(record2) then record2 = 0
					rsDB2("record2") = record2 + 1
					rsDB2.Update
				end if
				rsDB2.Close
			end if
			rsDB.Close
						
			set rsDB2 = nothing
			set rsDB = nothing
			
'			++++++++ end stats web counter component +++++++++++
'			++++++++++++++++++++++++++++++++++++++++++++++++++++			
			
			call saveTmpInstrumentsData() 'save the session variables
			'*** LinkedIn Update *** 
			if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
				'response.write "<br>process2 - inventory completed"
				Response.Redirect(lnkdinLogoutURL & "&qmsg=Inventory completed") 'return for LinkedIn completion
			else
				Response.Redirect("confirm.asp")
			end if
		end if 'not an Error

'		+++++++++++++++++++++++++++++++++++++++++++++++++++++
'		Error in the data - create error page and send emails
		dim html(20)
		html(1) = "<html><head><title>ASI inventory error check</title><link rel='stylesheet' href='https://assess.connectiveleadership.com/styles.css' type='text/css'></head><body background='images/background.gif'>"
		html(2) = "<div align='center'><center><table border='0' cellpadding='0' cellspacing='0' width='600'>"
		html(3) = "<tr><td align='center'><a href='https://assess.connectiveleadership.com'><img src='https://assess.connectiveleadership.com/images/banner_asi.gif' alt='Go to the CLI home page' border='0'></a></td></tr>"
		html(4) = "<tr><td width='600'>"
		html(5) = "<p align='center' class='fontHeading'><font color='#990000'>An error has occured!!</font></p>"
		html(6) = "<p class='fontLarge'>Errors reported:"
		html(7) = "<hr></p>"
		for c = 8 to 10
			if eCode(c-7) <> "" then
				html(c) = "<p class='fontMed'>" & eCode (c-7) & "</p>"
			end if
		next
		
		html(11) = "<p class='fontMed'>The inventory must be taken again.  Please start <a class='linkMed' href='https://assess.connectiveleadership.com/instruments/info.asp'>from the beginning</a> and try again or contact the <a class='linkMed' href='mailto:" & Application("adminEmail") & "?subject=ASI submission error'>webmaster</a> for help.</p>"
		html(12) = "<p class='fontMed'>Name: " & session("invFirstName") & " " & session("invLastName") & "<br>"
		html(13) = "<p class='fontMed'>Language: " & session("language") & "</p>"
		html(14) = "</td></tr></table></center></div></body></html>"
			
		for c = 1 to 14
			htmlString = htmlString & html(c)
		next
		
		if session("language") = "usa" or session("language") = "" or isNull(session("language"))then
			Response.Write( htmlString )
			else ' create error page in foreign language
				eMessage1 = "<img src='images/" & session("language") & "/section3_vText5" & ".gif' border='0'><br>&nbsp;<br>"' An error has occured
				eMessage2 = "<img src='images/" & session("language") & "/section3_vText6" & ".gif' border='0'><br>&nbsp;<br>"' Explanation
				eMessage3 = "<img src='images/" & session("language") & "/section3_vText7" & ".gif' border='0'><br>&nbsp;<br>"' must be taken again
				eMessage4 = "<a href='https://assess.connectiveleadership.com/instruments/info.asp'><img src='images/" & session("language") & "/section3_vText8" & ".gif' border='0'></a><br>&nbsp;<br>"' link to instruments
				eMessage5 = "<a href='mailto:" & Application("adminEmail") & "?subject=Foreign language ASI submission error'><img src='images/" & session("language") & "/section3_vText9" & ".gif' border='0'></a>"' contact webmaster
				
				html(1) = "<html><head><title>Foreign language ASI inventory error check</title><link rel='stylesheet' href='https://assess.connectiveleadership.com/styles.css' type='text/css'></head><body background='images/background.gif'>"
				foreignHtmlString = html(1) & html(2) & html(3) & html(4) & "<p align='center'>" & eMessage1 & eMessage2 & eMessage3 & eMessage4 & eMessage5 & "</p>" & html(14)
			
				Response.Write( foreignHtmlString )
		end if

		session("section1OK") = false
		session("section2OK") = false
		session("section2") = ""
		
		if not session("passAccess") then ' reset inventory vars if not logged in
			session("asiAllowed") = false
			session("oasiAllowed") = false
			session("assetAllowed") = false
			session("assetTaskAllowed") = false
			session("assetPosAllowed") = false
			session("aspAsiAllowed") = false
			session("aspOasiAllowed") = false
			session("resultsAccess") = false
			session("groupName") = ""
			session("groupCode") = 0
		end if

		if not sendEmail(Application("adminEmail"),Application("mainEmail"),"ASI inventory data error",htmlString,0) then ' ../ssi/form_process_functions.asp
			Response.Write ("<p align='center' class='fontLarge'>There has also been trouble sending an email to the webmaster. The error was: " & Mailer.Response)
			Response.Write ("<br>Please email this page to the <a class='linkMed' href='mailto:" & Application("adminEmail") & "?subject=ASI website'>" & Application("adminEmail") & "</a><br>")
			Response.Write ("and report the problem.  Thank you.</p>")
			else
				if session("language") = "usa" or session("language") = "" or isNull(session("language")) then
					session("language") = "usa"
					Response.Write ("<p align='center' class='fontMed'>An email has been sent to the webmaster and we will search for data from your inventory.</p>")
					else
						Response.Write ("<p align='center'><img src='images/" & session("language") & "/section3_vText10" & ".gif' border='0'></p>")' email sent note
				end if
		end if
		
		noBack = true

%>
		<!--#include virtual='/ssi/footer.asp'-->
<%
	end if ' vCode = v0

	function validateField(fieldNum)
		fieldValue = Request.Form( demog(fieldNum,0) )
		select case demog(fieldNum,2)
			case "0" ' drop down or radio form field
				if fieldValue = "0" or fieldValue = "" then fieldValue = null
			case "1" ' numeric field
				fieldValue = checkNull(fieldValue,"num")
			case "b" ' boolean  t/f
				fieldValue = checkNull(fieldValue,"t/f")
			case "b1" ' boolean  t/f
				fieldValue = checkNull(fieldValue,"t1/f")
			case else
				fieldValue = checkNull(fieldValue,demog(fieldNum,2))
		end select
		
		if fieldNum = 6 and fieldValue = "9" then fieldValue = null' # of children : 0 reserved for zero, 9 = no entry
		'response.write("<br><b>fieldNum=" & fieldNum & ", " & demog(fieldNum,0) & " = " & fieldValue & "</b>")
		validateField = fieldValue
	end function
%>
