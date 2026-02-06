	<!--#include virtual='/ssi/dbconn.asp'-->
	
<%
'	version 8.0 5/14/2004
'	12/12/01 Version 7.1  factor analysis

	Response.Buffer = true

	if not session("asiAllowed") and not session("oasiAllowed") then Response.Redirect("login_inventory.asp?task=logout")
	if not session("section1OK") or not session("section2OK") then Response.Redirect("info.asp?task=error")
	
	Session.Timeout = 30 ' reset
	
	Function checkNull(checkVar,fieldLen)
		If checkVar = "" then
			checkVar = Null
			Else
				If isNumeric(fieldLen) then checkVar = left(checkVar,fieldLen)
				If fieldLen = "date" then if not isDate(checkVar) then checkVar = Null
				If fieldLen = "num" then if not isNumeric(checkVar) then checkVar = Null
		End if
		if not isNull(checkVar) then
			checkVar = replace(checkVar,",",";")' replace ,
			checkVar = replace(checkVar,chr(34),";")' replace "
			checkVar = replace(checkVar,chr(39),";")' replace '
		end if
		checkNull = checkVar
	End function ' 8/14/01
	
	session("invTime") = Now()

	dim demog (32,2)
	if session("groupTypeID") = 2 and session("focalPerson")=1 then 'this is a focal person
		demog (1,0) = "fsex"
		demog (2,0) = "fage"
	else
		demog (1,0) = "sex"' database field names
		demog (2,0) = "age"
	end if
	demog (3,0) = "citizenship"
	demog (4,0) = "race"
	demog (5,0) = "marital_status"
	demog (6,0) = "children"
	demog (7,0) = "completed_education"
	demog (8,0) = "highest_degree"
	demog (9,0) = "other_degree"
	demog (10,0) = "degree_field"
	demog (11,0) = "student_status"
	demog (12,0) = "work_history"
	demog (13,0) = "part_time"
	demog (14,0) = "full_time"
	demog (15,0) = "employed_full_time"
	demog (16,0) = "retired"
	demog (17,0) = "employed_part_time"
	demog (18,0) = "homemaker_part_time"
	demog (19,0) = "unemployed"
	demog (20,0) = "homemaker_full_time"
	demog (21,0) = "volunteer"
	demog (22,0) = "level_within_work"
	demog (23,0) = "other_level"
	demog (24,0) = "years_at_present"
	demog (25,0) = "current_occupation_text"
	demog (26,0) = "current_job_title"
	demog (27,0) = "employer_type"
	demog (28,0) = "other_employer"
	demog (29,0) = "employers_field_text"
	demog (30,0) = "current_occupation" '  soc code - added 3/23/1
	demog (31,0) = "naicsCode" '  naics code - updated 4/28/1
	demog (32,0) = "MAJOR2" ' added 8/13/1
'					"employers_field" ' SIC code - not used 4/28/1

	demog (1,2) = 1' database field codes: 0=drop down, 1=numeric, >1 = length
	demog (2,2) = 1
	demog (3,2) = 0
	demog (4,2) = 0
	demog (5,2) = 0
	demog (6,2) = 1' special case
	demog (7,2) = 0
	demog (8,2) = 1
	demog (9,2) = 40
	demog (10,2) = 0
	demog (11,2) = 0
	demog (12,2) = 1
	demog (13,2) = 1
	demog (14,2) = 1
	demog (15,2) = 1
	demog (16,2) = 1
	demog (17,2) = 1
	demog (18,2) = 1
	demog (19,2) = 1
	demog (20,2) = 1
	demog (21,2) = 1
	demog (22,2) = 1
	demog (23,2) = 40
	demog (24,2) = 1
	demog (25,2) = 40
	demog (26,2) = 50
	demog (27,2) = 1
	demog (28,2) = 40
	demog (29,2) = 40
	demog (30,2) = 1' current_occupation - soc code
	demog (31,2) = 1' naicsCode - 
	demog (32,2) = 0 ' added 8/13/1
	
'	test for correct data
	dim eCode(3)
	
	timeOutText = "Although the L-BL Achieving Styles Inventory can usually be completed in approximately ten minutes, 60 minutes are allowed for you to complete each section.  If you started the inventory and took a long break, that could explain the error."
	
'	session("invFirstName") = ""
	
	if session("invFirstName") = "" then
		anError = true
		eCode(1) = "The data from section 1 has been lost.<br>" & timeOutText
	end if
	
'	session("section2") = "123123123123"
	
	if len (session("section2")) <> 50 then'	12/12/01 Version 7.1  factor analysis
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
	
'		iConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & instPathFactor & ";"
'		iConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & instPath & ";"
		iConn = instConn
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object

'		+++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++++++ save contact data to the database +++++++++
		rsDB.CursorLocation = 3
		rsDB.Open "contact", iConn, 1, 3
		rsDB.AddNew
			
		rsDB("dateAdded") = Date()
		rsDB("dateUpdated") = Date()
		rsDB("activeRecord") = true
				
		rsDB("personalPrivacy") = checkNull(session("orderSaved"),"t/f")
			
		rsDB("lblVersion") = checkNull(session("lblVersion"),10)
		session("groupCode") = checkNull(session("groupCode"),4)
		rsDB("groupCode") = checkNull(session("groupCode"),"num")
		
		rsDB("firstName") = checkNull(session("invFirstName"),25)
		rsDB("lastName") = checkNull(session("invLastName"),50)

		rsDB("email") = checkNull(session("invEmail"),50)
		rsDB("lblDate") = Date()
		rsDB("lblTime") = Time()
		rsDB("lblLength") = minTotal
	'	rsDB("userAgent") = left(Request.ServerVariables("HTTP_USER_AGENT"),50)
		rsDB("ASIlanguage") = 840 ' USA
		
		rsDB("fpSupervisor") = checkNull(session("relToFocalPerson1"),"int")
		rsDB("fpPrevSupervisor") = checkNull(session("relToFocalPerson2"),"int")
		rsDB("fpPeer") = checkNull(session("relToFocalPerson3"),"int")
		rsDB("fpDirectRpt") = checkNull(session("relToFocalPerson4"),"int")
		rsDB("fpClient") = checkNull(session("relToFocalPerson5"),"int")	
		
		rsDB.Update
		ID = rsDB("ID")' get ID # from autonumber field
		rsDB.Close
	
'		+++++++++++++++++++++++++++++++++++++++++++++++++++++
'		++++ save inventory_values data to the database +++++
		rsDB.Open "inventory_values", iConn, 1, 3
		rsDB.AddNew
		rsDB("ID") = ID
		for c = 1 to 45
			rsDB("q" & c ) = int(mid(session("section2"),c,1))
		next
		rsDB.Update
		rsDB.Close
		
'		++++ save extra factor inventory_values data to the database +++++
		rsDB.Open "factorA", iConn, 1, 3
		rsDB.AddNew
		rsDB("ID") = ID
		for c = 46 to 50
			rsDB("q" & c ) = int(mid(session("section2"),c,1))
		next
		rsDB.Update
		rsDB.Close

'		+++++++++++++++++++++++++++++++++++++++++++++++++++++
'		++++++++ save demographic data to the database ++++++
		rsDB.Open "demog", iConn, 1, 3
		rsDB.AddNew
		rsDB("ID") = ID
		for c = 1 to 32
			fieldValue = Request.Form( demog(c,0) )
			select case demog(c,2)
				case "0" ' drop down or radio form field
					if fieldValue = "0" or fieldValue = "" then fieldValue = null
				case "1" ' numeric field
					fieldValue = checkNull(fieldValue,"num")
				case else
					fieldValue = checkNull(fieldValue,demog(c,2))
			end select
		
			if c = 6 and fieldValue = "9" then fieldValue = null' # of children : 0 reserved for zero, 9 = no entry

			dbcol=demog(c,0)
			if demog(c,0)="fsex" then dbcol="sex"
			if demog(c,0)="fage" then dbcol="age"
			rsDB(dbcol) = fieldValue
		next
		rsDB.Update
		rsDB.Close

'		+++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++++ save userInfo data to the database ++++++++++
		rsDB.Open "userInfo", iConn, 1, 3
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
			
		if isNumeric(checkNull(session("groupCode"),"num")) then ' recalculate that groups log count entries
'			add nonbinary 01172020
'			rsDB.Open "SELECT info.groupCode, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountN, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.assetCount, infoinfo.asi360Count, infoinfo.asi360CountM, infoinfo.asi360CountF, infoinfo.asi360CountU FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE groupCode=" & session("groupCode"), logConn,1,3
			rsDB.Open "SELECT info.groupCode, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountN, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.aspAsiCount, infoInfo.aspAsiCountM, infoInfo.aspAsiCountF, infoInfo.aspAsiCountU, infoInfo.aspOasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount, infoinfo.asi360Count, infoinfo.asi360CountM, infoinfo.asi360CountF, infoinfo.asi360CountU, infoinfo.aspAsi360Count, infoinfo.aspAsi360CountM, infoinfo.aspAsi360CountF, infoinfo.aspAsi360CountU FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE groupCode=" & session("groupCode"), logConn,1,3
			if not rsDB.EOF then call setCount(session("groupCode"),false) ' ../ssi/asi_record_display.asp
			rsDB.Close
		end if
		
		set rsDB = nothing
		
		session("orderSaved") = false ' reset
		
		Response.Redirect("confirm.asp")
	end if 'not anError

'   +++++++++++++++++++++++++++++++++++++++++++++++++++++
'	Error in the data - create error page and send emails
	dim html(20)
	html(1) = "<html><head><title>Error checking for the instruments</title></head><body background='images/background.gif'>"
	html(2) = "<div align='center'><center><table border='0' cellpadding='0' cellspacing='0' width='600'>"
	html(3) = "<tr><td align='center'><a href='http://assess.connectiveleadership.com'><img src='http://assess.connectiveleadership.com/images/banner_asi.gif' alt='Go to the CLI home page' border='0' WIDTH='600' HEIGHT='74'></a></td></tr>"
	html(4) = "<tr><td width='600'>"
	html(5) = "<p align='center'><font size='5' color='#cc0000'>An error has occured!!</font></p>"
	html(6) = "<p><big>Errors reported:</big>"
	html(7) = "<hr></p>"
	for c = 8 to 10
		if eCode(c-7) <> "" then
			html(c) = "<p>" & eCode (c-7) & "</p>"
		end if
	next
	
	html(11) = "<p>The inventory must be taken again.  Please start <a href='http://assess.connectiveleadership.com/instruments/info.asp'>from the beginning</a> and try again or contact the <a href='mailto:webmaster@ConnectiveLeadership.com?subject=ASI submission error'>webmaster</a> for help.</p>"
	html(12) = "<p>Name: " & session("invFirstName") & " " & session("invLastName") & "</p>"
	
	html(13) = "</td></tr></table></center></div></body></html>"
		
	for c = 1 to 13
		textString = textString & html(c)
	next
		
	Response.Write( textString )

	session("section1OK") = false
	session("section2OK") = false
	session("section2") = ""
	session("passAccess") = "No"
	
'	+++++++++++++++++ Send email ++++++++++++++++
	if session("onWeb") then
		Set Mailer = Server.CreateObject("SMTPsvg.Mailer")
		Mailer.FromName = "asirelief"
		Mailer.FromAddress = "asirelief@ConnectiveLeadership.com"
		Mailer.RemoteHost = "mail.ConnectiveLeadership.com"
		Mailer.ContentType = "text/html"
		Mailer.AddRecipient "ASI data error", "webmaster@ConnectiveLeadership.com"
		Mailer.Subject = "ASI inventory data error"
		Mailer.BodyText = textString
		if Mailer.SendMail then
			Response.Write ("<p>An email has been sent to the webmaster and we will search for data from your inventory.</p>")
			else
            Response.Write ("<big>There has also been trouble sending an email to the webmaster. The error was: " & Mailer.Response)
            Response.Write ("<br>Please email this page to the <a href='mailto:webmaster@ConnectiveLeadership.com?subject=ASI website'>webmaster@ConnectiveLeadership.com</a><br>")
            Response.Write ("and report the problem.  Thank you.<big><br>")
	       end if
	end if
		
%>

<!--#include virtual='/ssi/footer.asp'-->

		