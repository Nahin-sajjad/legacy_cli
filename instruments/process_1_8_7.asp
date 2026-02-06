<%
'	version 8.0 5/14/2004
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

'	revised 10/28/6 : OASI will not display all demog questions like the ASI

	Response.Buffer = True

	if not session("asiAllowed") and not session("oasiAllowed") then Response.Redirect("login_inventory.asp?task=logout")
	if not session("section1OK") or not session("section2OK") then Response.Redirect("info.asp?task=error")

	Session.Timeout = 30 ' reset
%>
	
<!--#include virtual='/ssi/dbconn.asp'-->
	
<!--#include virtual='/ssi/functions_formatting.asp'-->
	
<!--#include virtual='/ssi/asi_record_display.asp'-->

<%	
	session("invTime") = Now()

	dim demog(50,2)' form and database field names
	demog(1,0) = "sex"
	demog(2,0) = "age"
	demog(3,0) = "citizenship"
	demog(4,0) = "race"
	demog(5,0) = "marital_status"
	demog(6,0) = "children"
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
	demog(39,0) = "currentCitizen"' extra fields for foreign version
	demog(40,0) = "citizenship_text"
	demog(41,0) = "degree_field_text"
	demog(42,0) = "MAJOR2_text"
	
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
	demog(33,2) = "b" ' new race fields added 3/12/2003
	demog(34,2) = "b"
	demog(35,2) = "b"
	demog(36,2) = "b"
	demog(37,2) = "b"
	demog(38,2) = "b"
	demog(39,2) = "b" ' new fields for foreign language version 8/1/2003
	demog(40,2) = 40
	demog(41,2) = 40
	demog(42,2) = 50
	
	for c = 1 to 42' get and validate form fields
		demog(c,1) = validateField(c) ' function
	next
	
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
		if isNull(demog(22,1)) then vCode = "13v" ' level_within_work
		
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
			
			if isNull(demog(42,1)) then vCode = "9v2" ' MAJOR2_text
			if isNull(demog(41,1)) then vCode = "9v" ' degree_field_text
'		end if
		
		if demog(8,1) = "7" and isNull(demog(9,1)) then vCode = "8v2" ' other_degree
		if isNull(demog(8,1)) then vCode = "8v" ' highest_degree
		
		if isNull(demog(7,1)) then vCode = "7v" ' completed_education

		if session("lblVersion") = "13R" then
			if isNull(demog(6,1)) then vCode = "6v" ' children
			if isNull(demog(5,1)) then vCode = "5v" ' marital_status
		end if
		
		if demog(33,1) = "True" or demog(32,1) = "True" or demog(35,1) = "True" or demog(36,1) = "True" or demog(37,1) = "True" or demog(38,1) = "True" then vOK = true else vCode = "4v" 'race
		
		if demog(39,1) = "False" and isNull(demog(40,1)) then vCode = "3v2" 'citizenship
		if demog(39,1) = "True" or demog(39,1) = "False" then vOK = true else vCode = "3v" 'citizenship
		
		if isNumeric(demog(2,1)) then' age
			if demog(2,1) < 10 or demog(2,1) > 99 then vCode = "2v"
			else
				vCode = "2v"
		end if

		if demog(1,1) = "1" or demog(1,1) = "2" then vOK = true else vCode = "1v" 'sex
		
'		is the form filled out properly?
		if vCode <> "v0" then' error
			formFields = ""
			for c = 1 to 42' use extra fields for foreign version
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
			<script language="JavaScript">
			<!--
				var form = document.forms[0];
			//-->
			</script>
			<link rel="stylesheet" href="../styles.css" type="text/css">
			</head>

			<body background="../images/background.gif" onLoad='document.forms[0].submit();'><!---->
			
			<noscript>
				<!--#include virtual='/ssi/banner.asp'-->
				<p align='center' class='fontHeading'><%=vText(1)%><br>&nbsp;</p>
			</noscript>
			
			<form method='post' action='section3_foreign.asp?vCode=<%=vCode%>' name='validateForm'>
				<input type='hidden' name='formFields' value='<%=formFields%>'>
			</form>
			
			<noscript>
				<div align='center'><a href='javascript:document.forms[0].submit();'><%=vText(2)%></a></div>
			</noscript>
			
			</body>
			</html>
<%
		end if ' vCode <> "v0"
		
'		++++++++++++  set foreign language only specific fields
		demog(3,1) = null ' citizenship code
		demog(10,1) = null ' degree_field code
		demog(32,1) = null ' MAJOR2 code
		
		if demog(39,1) = "True" or demog(39,1) = "true" then ' current citizen checked
			select case session("language")' citizenship
				case "english"
					demog(3,1) = 840 ' was 592
				case "thai"
					demog(3,1) = 754 ' was 565
			end select
			
		end if
		
	end if ' session("language") <> "usa"

	if vCode = "v0" then ' no errors
'		+++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++ test for correct data from all 3 sections +++++

		dim eCode(3)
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
				case else
					ASIlanguage = 840 ' USA
			end select
			
			rsDB.Open "contact", instConn, 1, 3
			rsDB.AddNew
			
			rsDB("dateAdded") = Date()
			rsDB("dateUpdated") = Date()
			rsDB("activeRecord") = true
				
			rsDB("lblVersion") = checkNull(session("lblVersion"),4)
			session("groupCode") = checkNull(session("groupCode"),4)
			rsDB("groupCode") = checkNull(session("groupCode"),"num")
			
			rsDB("firstName") = checkNull(session("invFirstName"),25)
			rsDB("lastName") = checkNull(session("invLastName"),50)

			rsDB("email") = checkNull(session("invEmail"),50)
			rsDB("lblDate") = Date()
			rsDB("lblTime") = Time()
			rsDB("lblLength") = minTotal
		'	rsDB("userAgent") = checkNull(Request.ServerVariables("HTTP_USER_AGENT"),50)
			rsDB("ASIlanguage") = checkNull(ASIlanguage,"int")
			
			rsDB.Update
			ID = rsDB("ID")' get ID # from autonumber field
			rsDB.Close
		
'			+++++++++++++++++++++++++++++++++++++++++++++++++++++
'			++++ save inventory_values data to the database +++++
			rsDB.Open "inventory_values", instConn, 1, 3
			rsDB.AddNew
			rsDB("ID") = ID
			for c = 1 to 45
				rsDB("q" & c ) = int(mid(session("section2"),c,1))
			next
			rsDB.Update
			rsDB.Close

'			+++++++++++++++++++++++++++++++++++++++++++++++++++++
'			++++++++ save demographic data to the database ++++++
			rsDB.Open "demog", instConn, 1, 3
			rsDB.AddNew
			rsDB("ID") = ID
			for c = 1 to 42
				rsDB(demog(c,0)) = demog(c,1) ' fields validated already
			next
			rsDB.Update
			rsDB.Close
			
'			+++++++++++++++++++++++++++++++++++++++++++++++++++++
'			+++++++ save userInfo data to the database ++++++++++
			rsDB.Open "userInfo", instConn, 1, 3
			rsDB.AddNew
			rsDB("ID") = ID

			rsDB("address") = checkNull(session("invAddress"),50)
			rsDB("address2") = checkNull(session("invAddress2"),50)
			rsDB("city") = checkNull(session("invCity"),30)
			rsDB("state") = checkNull(session("invState"),30)
			rsDB("zip") = checkNull(session("invZip"),20)
			rsDB("country") = checkNull(session("invCountry"),"int")
			rsDB("phoneNum") = checkNull(session("invPhone"),30)
			rsDB("whoEntered") = "Self administered"
			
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
		
			rsDB.Update
			rsDB.Close
		
			session("asiID") = ID
			session("section1OK") = false
			session("section2OK") = false
			session("section2") = ""
		
		'	recalculate that groups log count entries
			set rsDB2 = Server.CreateObject("ADODB.Recordset")
			if isNumeric(checkNull(session("groupCode"),"num")) then
				rsDB.Open "SELECT info.groupCode,info.asiCount,info.asiCountM,info.asiCountF,info.asiCountU,info.oasiCount,info.assetCount FROM info WHERE groupCode=" & checkNull(session("groupCode"),"num"), logConn,1,3
				if not rsDB.EOF then call setCount(checkNull(session("groupCode"),"num"),false) ' ../ssi/asi_record_display.asp
				rsDB.Close
			end if
		
			Set rsDB = Nothing
			Set rsDB2 = Nothing
		
			Response.Redirect("confirm.asp")
		end if 'not anError

'		+++++++++++++++++++++++++++++++++++++++++++++++++++++
'		Error in the data - create error page and send emails
		dim html(20)
		html(1) = "<html><head><title>ASI inventory error check</title><link rel='stylesheet' href='http://assess.connectiveleadership.com/styles.css' type='text/css'></head><body background='images/background.gif'>"
		html(2) = "<div align='center'><center><table border='0' cellpadding='0' cellspacing='0' width='600'>"
		html(3) = "<tr><td align='center'><a href='http://assess.connectiveleadership.com'><img src='http://assess.connectiveleadership.com/images/banner_asi.gif' alt='Go to the ASI home page' border='0'></a></td></tr>"
		html(4) = "<tr><td width='600'>"
		html(5) = "<p align='center' class='fontHeading'><font color='#990000'>An error has occured!!</font></p>"
		html(6) = "<p class='fontLarge'>Errors reported:"
		html(7) = "<hr></p>"
		for c = 8 to 10
			if eCode(c-7) <> "" then
				html(c) = "<p class='fontMed'>" & eCode (c-7) & "</p>"
			end if
		next
		
		html(11) = "<p class='fontMed'>The inventory must be taken again.  Please start <a class='linkMed' href='http://assess.connectiveleadership.com/instruments/info.asp'>from the beginning</a> and try again or contact the <a class='linkMed' href='mailto:" & Application("adminEmail") & "?subject=ASI submission error'>webmaster</a> for help.</p>"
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
				eMessage4 = "<a href='http://assess.connectiveleadership.com/instruments/info.asp'><img src='images/" & session("language") & "/section3_vText8" & ".gif' border='0'></a><br>&nbsp;<br>"' link to instruments
				eMessage5 = "<a href='mailto:" & Application("adminEmail") & "?subject=Foreign language ASI submission error'><img src='images/" & session("language") & "/section3_vText9" & ".gif' border='0'></a>"' contact webmaster
				
				html(1) = "<html><head><title>Foreign language ASI inventory error check</title><link rel='stylesheet' href='http://assess.connectiveleadership.com/styles.css' type='text/css'></head><body background='images/background.gif'>"
				foreignHtmlString = html(1) & html(2) & html(3) & html(4) & "<p align='center'>" & eMessage1 & eMessage2 & eMessage3 & eMessage4 & eMessage5 & "</p>" & html(14)
			
				Response.Write( foreignHtmlString )
		end if

		session("section1OK") = false
		session("section2OK") = false
		session("section2") = ""
		
		if not session("passAccess") then ' reset inventory vars if not logged in
			session("asiAllowed") = false
			session("oasiAllowed") = false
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
			case else
				fieldValue = checkNull(fieldValue,demog(fieldNum,2))
		end select
		
		if fieldNum = 6 and fieldValue = "9" then fieldValue = null' # of children : 0 reserved for zero, 9 = no entry
		validateField = fieldValue
	end function
%>
