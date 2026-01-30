<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/asi_record_display.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->
<!-- getGroupLeaderEmail -->

<%
'	+++++	Define page vars
	frameName = "inventory"
	
	function addZero(theNumber)' not the same as ssi/display_functions.asp addZero
		if theNumber = Int(theNumber) then  'Add .0 to integer scores ex. 4 = 4.0
			theNumber = theNumber & ".0"
		end if
		addZero = theNumber
	end function
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	set rsDB2 = Server.CreateObject("ADODB.Recordset")
	
'	if Request.QueryString("task") = "remove" then ' moved to inventory_remove.asp
	
	dim demog(65,2)
	demog(1,0) = "sex"' database field names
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
	demog(31,0) = "naicsCode" '  sic code - added 3/23/1
	demog(32,0) = "MAJOR2" ' added 8/13/1
	demog(33,0) = "race1" ' added 3/12/2003 : race category split to allow multi select
	demog(34,0) = "race2"
	demog(35,0) = "race3"
	demog(36,0) = "race4"
	demog(37,0) = "race5"
	demog(38,0) = "race6"
	demog(39,0) = "newrace1"	'added 10/9/2010 to replace race1-6 fields with 2010 census race/ethnicity fields 1-20
	demog(40,0) = "newrace2"
	demog(41,0) = "newrace3"
	demog(42,0) = "newrace4"
	demog(43,0) = "newrace5"
	demog(44,0) = "newrace6"
	demog(45,0) = "newrace7"
	demog(46,0) = "newrace8"
	demog(47,0) = "newrace9"
	demog(48,0) = "newrace10"
	demog(49,0) = "newrace11"
	demog(50,0) = "newrace12"
	demog(51,0) = "newrace13"
	demog(52,0) = "newrace14"
	demog(53,0) = "newrace15"
	demog(54,0) = "newrace16"
	demog(55,0) = "newrace17"
	demog(56,0) = "newrace18"
	demog(57,0) = "newrace19"
	demog(58,0) = "newrace20"
	demog(59,0) = "newrace"
	demog(60,0) = "levelWithinUM"
	demog(61,0) = "levelWithinMM"
	demog(62,0) = "levelWithinFLS"
	demog(63,0) = "levelWithinPNS"
	demog(64,0) = "levelWithinSC"
	demog(65,0) = "levelWithinOther"
	
	demog(1,2) = 1' database field codes: 0=drop down, 1=numeric, >1 = length , b = t/f, b1 = t1/f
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
	demog(25,2) = 40
	demog(26,2) = 50
	demog(27,2) = 1
	demog(28,2) = 40
	demog(29,2) = 40
	demog(30,2) = 1' current_occupation - soc code
	demog(31,2) = 1' naicsCode - 
	demog(32,2) = 0 ' MAJOR2 - added 8/13/1
	demog(33,2) = "b1" ' new race fields added 8/13/1
	demog(34,2) = "b1"
	demog(35,2) = "b1"
	demog(36,2) = "b1"
	demog(37,2) = "b1"
	demog(38,2) = "b1"
	demog(39,2) = "b1" 'added for new ethnicity 10/9/2010
	demog(40,2) = "b1"
	demog(41,2) = "b1"
	demog(42,2) = "b1"
	demog(43,2) = "b1"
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
	demog(59,2) = 0
	demog(60,2) = "b1"
	demog(61,2) = "b1"
	demog(62,2) = "b1"
	demog(63,2) = "b1"
	demog(64,2) = "b1"
	demog(65,2) = "b1"
	
'	+++++	Code in asi/instruments_results_id.asp and admin/inventory_update.asp
	noEmail = false
	emailSent = false
	if Request.QueryString("task") = "sendCodes" then ' from inventory_nav.asp - email ASI ID# and last name to a user for results viewing
		ID = Request.QueryString("ID")
		if Request.form("ID") <> "" and isNumeric(Request.form("ID")) then ID = Request.form("ID")
		if not isNumeric(ID) or ID = "" then noEmail = true
		
		SQL = "SELECT ID, groupCode, firstName, lastName, email FROM instruments.contact WHERE contact.ID = " & ID
		rsDB.Open SQL, instConn, 0,1
		if rsDB.BOF and rsDB.EOF then ' no records found
			noEmail = true
			else
				groupCode = rsDB("groupCode")
				firstName = rsDB("firstName")
				lastName = rsDB("lastName")
				email = parseEmail(rsDB("email"))
'				+++++	Code in asi/instruments_results_id.asp and admin/inventory_update.asp				
				userConfirmText = "<table width='592' border='0' cellpadding='6' cellspacing='0' align='center'><tr><td colspan='2'><a href='https://assess.connectiveleadership.com'><img src='https://assess.connectiveleadership.com/images/banner_asi_580w.gif' /></a>&nbsp;</td></tr><tr><td>"
				userConfirmText = userConfirmText & firstName & " " & lastName & ",<br><br>"
				userConfirmText = userConfirmText & "Here are instructions and login information needed to view the results of your Connective Leadership Assessment online.<br><br>"
				userConfirmText = userConfirmText & "Please visit the Connective Leadership Institute website at: https://" & Application("vanityDomainNameFull") &"/instruments/login_inventory.asp?passLevel=results, and login using the following credentials:<br><br>"
				userConfirmText = userConfirmText & "CLI ID#: <strong>" & rsDB("ID")&"</strong><br>"
				userConfirmText = userConfirmText & "Last Name: <strong>" & lastName & vbCrLf & "</strong><br><br>"
				userConfirmText = userConfirmText & "The polar graph and narrative text will display.  You may return to the CLI website and view your results at any time.<br><br>"
				userConfirmText = userConfirmText & "Thank you for using a Connective Leadership Instrument.  Please feel free to contact us with any questions you may have.</td></tr>"	
				userConfirmText = userConfirmText & "<tr><td>"&Application("companyName") &"<br>"
				userConfirmText = userConfirmText & "www." & Application("vanityDomainName")&"<br>"
				userConfirmText = userConfirmText & Application("phoneNum")&"</td></tr></table>"

		end if ' rsDB.BOF and rsDB.EOF
		rsDB.Close
		
		if isNull(email) then noEmail = true
		
		Session("searchField") = "groupCode"
		Session("searchText") = groupCode

'		Send email
'		userEmailSubject = Application("companyInitials") & " " & pageTitle
		userEmailSubject = Application("companyInitials") & " Assessment Results Access"
		if not noEmail and sendEmail(email,Application("companyName")&"<"&Application("mainEmail")&">",userEmailSubject,userConfirmText,0) then ' functions_formatting.asp
			
'			+++++	Record this request in the leads system	
			rsDB2.CursorLocation = 3
			rsDB2.Open "records.account", recordsConn, 1, 3 ' create a new account record
			rsDB2.addNew
			rsDB2("activeRecord") = 1
			rsDB2("dateAdded") = date()
			rsDB2("dateUpdated") = date()
			rsDB2("accountType") = 9  ' password request
			rsDB2("acceptOffers") = 0
			rsDB2("firstName") = firstName
			rsDB2("lastName") = lastName
			rsDB2("email") = email
			rsDB2("password") = null
			rsDB2.Update
			newID = rsDB2("ID")
			rsDB2.Close
				
			rsDB2.Open "records.accountInfo", recordsConn, 1, 3 ' create a new record
			rsDB2.Addnew
			rsDB2("ID") = newID	
			rsDB2("shipName") = checkNull("Group " & groupCode & ", ID #" & ID,50)			
			rsDB2.Update
			rsDB2.Close
			
'			+++++++++++++++++++++++++++++++++++++++++++++++++++++++
'			+++++	Create email body for group leader
			autoEmailTitle = "<b>" & userEmailSubject & "</b><br>(Automatic Administrative email)<br>&nbsp;"
			autoEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
			autoEmailTitleHtml = autoEmailTitleHtml & "  <td colspan='" & emailColSpan & "'>" & autoEmailTitle & "</td>" & chr(10)
			autoEmailTitleHtml = autoEmailTitleHtml & "</tr>" & chr(10)
				
			autoEmailInfoHtml = "<tr><td colspan='" & emailColSpan & "'>The password to access Inventory results online has been requested and emailed to " & firstName & " " & lastName & " from your group #" & groupCode & ".</td></tr>" '  & " at " & email & "
			
'			+++++	Assemble page to email to the site manager
			autoEmailSubject = userEmailSubject & " (Administrative copy)"
			autoEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoEmailTitleHtml & autoEmailInfoHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
'			Response.Write ( autoEmailMessage )

'			+++++	Email copy to the group leader
			leaderID = getMemberIDfromGroupCode(groupCode) ' functions_extras
			call sendEmail(getGroupLeaderEmail(leaderID),makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'			call sendEmail(getGroupLeaderEmail(ID),makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'			+++++	Email copy to the site admin
'			call sendEmail(application("adminEmail"),makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting


			set rsDB = nothing
			Response.Redirect("inventory.asp?msgCode=10&search=hold&groupCode=" & groupCode)' success
			else
				set rsDB = nothing
				if isNull(email) then Response.Redirect("inventory.asp?msgCode=15&search=hold&groupCode=" & groupCode)' failure - no email
				Response.Redirect("inventory.asp?msgCode=11&search=hold&groupCode=" & groupCode)' failure
		end if
	end if ' sendCodes

	ID = Request.QueryString("ID") ' 0 if a new record
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	ID = cLng(ID)
	
	dateAdded = checkNull(Request.Form("dateAdded"),"date")
	dateUpdated = checkNull(Request.Form("dateUpdated"),"date")
	activeRecord = checkNull(Request.Form("activeRecord"),"t/f")
	personalPrivacy = checkNull(Request.Form("personalPrivacy"),"t/f")
	
	lblVersion = checkNull(Request.Form("lblVersion"),10)
	groupCode = checkNull(Request.Form("groupCode"),"num")

	lblDate = checkNull(Request.Form("lblDate"),"date")
	lblTime = checkNull(Request.Form("lblTime"),"date")
	firstName = checkNull(capFirst(Request.Form("firstName")),25)
	lastName = checkNull(capFirst(Request.Form("lastName")),50)
	address = checkNull(Request.Form("address"),50)
	address2 = checkNull(Request.Form("address2"),50)
	city = checkNull(capFirst(Request.Form("city")),30)
	state = checkNull(Request.Form("state"),30)
	zip = checkNull(Request.Form("zip"),20)
	country = checkNull(Request.Form("country"),"int")
	phoneNum = checkNull(parsePhoneNum(Request.Form("phoneNum")),30)
	email = checkNull(Request.Form("email"),50)
	asiLanguage = checkNull(Request.Form("asiLanguage"),"int")
	pdfToken = checkNull(Request.Form("pdfToken"),32)

	fpSupervisor = checkNull(Request.Form("fpSupervisor"),"int")
	fpPrevSupervisor = checkNull(Request.Form("fpPrevSupervisor"),"int")
	fpPeer = checkNull(Request.Form("fpPeer"),"int")
	fpDirectRpt = checkNull(Request.Form("fpDirectRpt"),"int")
	fpClient = checkNull(Request.Form("fpClient"),"int")

	the45Scores = checkNull(Request.Form("the45Scores"),45)
	
	dim scores(3,10)'  0=name, 1=style score, 2=standard dev, 3=style number ID (1-9)
	for c = 1 to 9
		scores(1,c) = addZero(Request.Form("style" & c))
	next
	cMean = checkNull(Request.Form("cMean"),"num")
	
'	demog table fields
	for c = 1 to 59
		demog(c,1) = Request.Form(demog(c,0))
		'response.write("<br>c=" & c & ", name=" & demog(c,0) & ", value=" & demog(c,1))
	next
	
'	If this is not an admin logged in, restrict Group Leaders to one group
	if not session("adminAccess") and session("groupCode") <> groupCode then Response.Redirect("menu_group_leader.asp?msgCode=1")

'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = ""

	if not isNull(email) and isNull(parseEmail(email)) then eCode = eCode & "4" end if
	
	if not isNull(the45Scores) then ' there are values entered
		if not isNumeric(the45Scores) or len(the45Scores) <> 45 then eCode = eCode & "5" end if
		for c = 1 to 45
			if int(mid(the45Scores,c,1)) < 1 or int(mid(the45Scores,c,1)) > 7 then
				eCode = eCode & "5"
				exit for
			end if
		next
	end if
	
	for c = 1 to 9
		if scores(1,c) < 1 or scores(1,c) > 7 then eCode = eCode & "2" end if
	next
	if not isNumeric(cMean) then eCode = eCode & "3"
	
	if not isNumeric(groupCode) then eCode = eCode & "1"
	
'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++

'	Save info to the database
	if eCode = "" then ' no errors
		if ID = 0 then ' create new record and set ID
			newRecord = true
			rsDB.CursorLocation = 3
			rsDB.Open "instruments.contact", instConn, 1, 3 ' create new record
			rsDB.AddNew
			fillDefaultValueTinyInt(rsDB)
			rsDB("dateAdded") = date()
			rsDB("lblVersion") = lblVersion
			rsDB("lblTime") = FormatDateTime(Time(),4)
			rsDB("lblLength") = 0
			rsDB("activeRecord") = 0
			rsDB("personalPrivacy") = 0
			rsDB.Update
			ID = rsDB("ID")
			rsDB.Close
			
			rsDB.Open "instruments.userInfo", instConn, 1, 3 ' create new record
			rsDB.AddNew
			fillDefaultValueTinyInt(rsDB)
			rsDB("ID") = ID
			rsDB("whoEntered") = checkNull(session("groupName"),50)
			rsDB("assetComposite") = 0
			rsDB.Update
			rsDB.Close
			
			rsDB.Open "instruments.demog", instConn, 1, 3 ' create new record
			rsDB.AddNew
			fillDefaultValueTinyInt(rsDB)
			rsDB("ID") = ID
			rsDB.Update
			rsDB.Close

			rsDB.Open "instruments.inventory_values", instConn, 1, 3 ' create new record
			rsDB.AddNew
			fillDefaultValueTinyInt(rsDB)
			rsDB("ID") = ID
			rsDB.Update
			rsDB.Close	
		end if ' ID = 0
		
'		Update the record
		SQL = "SELECT contact.* FROM instruments.contact WHERE (contact.ID = " & ID & ")"
		rsDB.Open SQL, instConn, 1, 3
	
		'rsDB("dateUpdated") = date()
		rsDB("dateUpdated") = setDateTimeForTSQL()
		rsDB("activeRecord") = BoolToInt(activeRecord)
		rsDB("personalPrivacy") = BoolToInt(personalPrivacy)
		rsDB("groupCode") = groupCode
		
		rsDB("lblDate") = lblDate
		rsDB("firstName") = ProtectSQL(firstName)
		rsDB("lastName") = ProtectSQL(lastName)

		rsDB("fpSupervisor") = fpSupervisor
		rsDB("fpPrevSupervisor") = fpPrevSupervisor
		rsDB("fpPeer") = fpPeer
		rsDB("fpDirectRpt") = fpDirectRpt
		rsDB("fpClient") = fpClient

		rsDB("email") = checkNull(email,50)
		rsDB.Update
		rsDB.Close

		SQL = "SELECT userInfo.* FROM instruments.userInfo WHERE (ID = " & ID & ")"
		rsDB.Open SQL, instConn, 1, 3
		
		rsDB("address") = address
		rsDB("address2") = address2	
		rsDB("city") = city		
		rsDB("state") = state
		rsDB("zip") = zip
		rsDB("country") = country
		rsDB("phoneNum") = phoneNum

		rsDB("pdfToken") = Null
	
		
'		rsDB("userAgent") = left(Request.ServerVariables("HTTP_USER_AGENT"),50)
		
		for c = 1 to 9
			rsDB("style" & c) = scores(1,c)
		next
		rsDB("cMean") = cMean
		
		rsDB.Update
		rsDB.Close

'		+++++	Save inventory_values to the database ++++++
		SQL = "SELECT inventory_values.* FROM instruments.inventory_values WHERE ID = " & ID
		rsDB.Open SQL, instConn, 1, 3
		for c = 1 to 45
			rsDB("q" & c) = int(mid(the45Scores,c,1))
		next
		rsDB.Update
		rsDB.Close	
			
'		+++++	Save demographic data to the database ++++++
		rsDB.Open "SELECT demog.* FROM instruments.demog WHERE ID=" & ID , instConn, 1, 3			
				
		for c = 1 to 59
			fieldValue = Request.Form(demog(c,0))
			'response.write("<br>c=" & c & ", " &  demog(c,0) & ", " & demog(c,2) & ", value=" & fieldValue)
			select case demog(c,2)
				case "0" ' drop down or radio form field
					if fieldValue = "0" or fieldValue = "" then fieldValue = null
				case "1" ' numeric field
					fieldValue = checkNull(fieldValue,"num")
				case "b1" ' boolean  t1/f
					fieldValue = CBool(checkNull(fieldValue,"t1/f"))
				case "b" ' boolean  t/f
					fieldValue = CBool(checkNull(fieldValue,"t/f"))
				case else
					fieldValue = checkNull(fieldValue,demog(c,2))
			end select
			
			if c = 6 and fieldValue = "9" then fieldValue = null' # of children : 0 reserved for zero, 9 = no entry

			'response.write("<br>c=" & c & ", " &  demog(c,0) & ", " & demog(c,2) & ", value=" & fieldValue)
			'if c=59 then fieldValue = "ab"
			rsDB(demog(c,0)) = fieldValue
		next

		for c=60 to 65
			rsDB(demog(c,0))=False
		next
		select case demog(22,1)
			case 1: rsDB(demog(60,0))=True
			case 2: rsDB(demog(61,0))=True
			case 3: rsDB(demog(62,0))=True
			case 4: rsDB(demog(63,0))=True
			case 7: rsDB(demog(64,0))=True
			case 8: rsDB(demog(65,0))=True
		end select
		rsDB.Update
		rsDB.Close

'		+++++	Recalculate that groups log count entries
'		add field for nonbinary 01172020
		set rsDB2 = Server.CreateObject("ADODB.Recordset") ' call setCount()
		if newRecord then 
			if isNumeric(checkNull(groupCode,"num")) then
'				rsDB.Open "SELECT info.groupCode, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountN, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount, infoinfo.asi360Count, infoinfo.asi360CountM, infoinfo.asi360CountF, infoinfo.asi360CountU, infoinfo.aspAsi360Count, infoinfo.aspAsi360CountM, infoinfo.aspAsi360CountF, infoinfo.aspAsi360CountU FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE groupCode=" & groupCode, logConn,1,3
				rsDB.Open "SELECT info.groupCode, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountN, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount, infoInfo.aspAsiCount, infoInfo.aspAsiCountM, infoInfo.aspAsiCountF, infoInfo.aspAsiCountU, infoInfo.aspOasiCount, infoInfo.asi360Count, infoInfo.asi360CountM, infoInfo.asi360CountF, infoInfo.asi360CountU, infoInfo.aspAsi360Count, infoInfo.aspAsi360CountM, infoInfo.aspAsi360CountF, infoInfo.aspAsi360CountU FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE groupCode=" & groupCode, logConn,1,3
				if not rsDB.EOF then call setCount(groupCode,false) ' ../ssi/asi_record_display.asp
				rsDB.Close
			end if
		end if
		
		Set rsDB = Nothing
		Set rsDB2 = Nothing
		
	'	if Session("searchField") = "" or isNull(Session("searchField")) then
	'		Session("searchField") = "docName"
	'		Session("searchText") = docName
	'	end if
		
		if newRecord then		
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

				SQL = "SELECT record2, monthID FROM stats.monthlyData WHERE statDate='" & year(currentDate) & "-" & month(currentDate) & "-01'"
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
			
		end if
		

'		delete old pdf if it exists
'		++++++++++++++++++++++++++++++++++++++++++++++++++++
		if not(pdfToken = "") then
			dim fs,path
			set fs=Server.CreateObject("Scripting.FileSystemObject")
			path=Server.MapPath("\results\pdf\single\" & pdfToken)
			if fs.FolderExists(path) then 
				fs.DeleteFolder(path)
				'response.write(path)
				'response.end
			end if
			'response.write(path)
		end if
'		++++++++ end delete old pdf ++++++++++++++++++++++++
'		++++++++++++++++++++++++++++++++++++++++++++++++++++


		Response.Redirect( frameName & "_edit.asp?ID=" & ID )
	'	if newRecord then Response.Redirect( frameName & ".asp?msgCode=3&search=hold")' new record added
	'	Response.Redirect( frameName & ".asp?msgCode=2&search=hold")' record updated

		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body onLoad='document.forms[0].submit();'>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_edit.asp?ID=" & ID & "&eCode=" & eCode & "' id=form1 name=form1>" & chr(10))
			Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateUpdated' value=""" & dateUpdated & """>" & chr(10))
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
			Response.Write("<input type='hidden' name='personalPrivacy' value=""" & personalPrivacy & """>" & chr(10))
			Response.Write("<input type='hidden' name='lblVersion' value=""" & lblVersion & """>" & chr(10))
			Response.Write("<input type='hidden' name='groupCode' value=""" & Request.Form("groupCode") & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='lblDate' value=""" & lblDate & """>" & chr(10))
			Response.Write("<input type='hidden' name='lblTime' value=""" & lblTime & """>" & chr(10))
			Response.Write("<input type='hidden' name='firstName' value=""" & firstName & """>" & chr(10))
			Response.Write("<input type='hidden' name='lastName' value=""" & lastName & """>" & chr(10))
			Response.Write("<input type='hidden' name='address' value=""" & address & """>" & chr(10))
			Response.Write("<input type='hidden' name='address2' value=""" & address2 & """>" & chr(10))
			Response.Write("<input type='hidden' name='city' value=""" & city & """>" & chr(10))
			Response.Write("<input type='hidden' name='state' value=""" & state & """>" & chr(10))
			Response.Write("<input type='hidden' name='zip' value=""" & zip & """>" & chr(10))
			Response.Write("<input type='hidden' name='country' value=""" & country & """>" & chr(10))
			Response.Write("<input type='hidden' name='phoneNum' value=""" & phoneNum & """>" & chr(10))
			Response.Write("<input type='hidden' name='email' value=""" & email & """>" & chr(10))
			Response.Write("<input type='hidden' name='asiLanguage' value=""" & asiLanguage & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='dateDeleted' value=""" & dateDeleted & """>" & chr(10))
			Response.Write("<input type='hidden' name='deletedByAdminID' value=""" & deletedByAdminID & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='the45Scores' value=""" & the45Scores & """>" & chr(10))
'			style1 to style9 are session vars
			for c = 1 to 9
				Response.Write("<input type='hidden' name='style" & c & "' value=""" & scores(1,c) & """>" & chr(10))
			next
			Response.Write("<input type='hidden' name='cMean' value=""" & cMean & """>" & chr(10))
			
			for c = 1 to 59
				Response.Write("<input type='hidden' name='" & demog(c,0) & "' value=""" & demog(c,1) & """>" & chr(10))
			next
		
'			++++	Incomplete
'			Add styles, cMean and demographics
			Response.Write("<noscript><input type='submit' value='Error - return to the form' id='submit1' name='submit1'></form></body></html>" & chr(10))
			Response.flush
	end if ' eCode <> ""
%>