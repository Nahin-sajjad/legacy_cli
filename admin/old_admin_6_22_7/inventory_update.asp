<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")

%>

<!--#include virtual='/ssi/dbconn.asp'-->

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
	
'	if Request.QueryString("task") = "remove" then ' moved to inventory_remove.asp
	
	dim demog(38,2)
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
	demog(25,2) = 40
	demog(26,2) = 50
	demog(27,2) = 1
	demog(28,2) = 40
	demog(29,2) = 40
	demog(30,2) = 1' current_occupation - soc code
	demog(31,2) = 1' naicsCode - 
	demog(32,2) = 0 ' MAJOR2 - added 8/13/1
	demog(33,2) = "b" ' new race fields added 8/13/1
	demog(34,2) = "b"
	demog(35,2) = "b"
	demog(36,2) = "b"
	demog(37,2) = "b"
	demog(38,2) = "b"
	
'	+++++	Code in asi/instruments_results_id.asp and admin/inventory_update.asp
	noEmail = false
	emailSent = false
	if Request.QueryString("task") = "sendCodes" then ' from inventory_nav.asp - email ASI ID# and last name to a user for results viewing
		ID = Request.QueryString("ID")
		if Request.form("ID") <> "" and isNumeric(Request.form("ID")) then ID = Request.form("ID")
		if not isNumeric(ID) or ID = "" then noEmail = true
		
		SQL = "SELECT contact.ID, contact.groupCode, contact.firstName, contact.lastName, contact.email FROM contact WHERE contact.ID = " & ID
		rsDB.Open SQL, instConn, 0,1
		if rsDB.BOF and rsDB.EOF then ' no records found
			noEmail = true
			else
				groupCode = rsDB("groupCode")
				firstName = rsDB("firstName")
				lastName = rsDB("lastName")
				email = parseEmail(rsDB("email"))
'				+++++	Code in asi/instruments_results_id.asp and admin/inventory_update.asp				
'				Prepare email
				userConfirmText = firstName & " " & lastName & "," & vbCrLf & vbCrLf
				userConfirmText = userConfirmText & "Here are instructions and login information needed to view the results of your Inventory online." & vbCrLf & vbCrLf
				userConfirmText = userConfirmText & "Please visit the Achieving Styles website at http://assess.connectiveleadership.com/instruments/login_inventory.asp?passLevel=results and enter your ASI ID# and Last Name." & vbCrLf & vbCrLf
				userConfirmText = userConfirmText & "Enter your:" & vbCrLf
				userConfirmText = userConfirmText & "ASI ID#: " & rsDB("ID") & vbCrLf
				userConfirmText = userConfirmText & "Last Name: " & lastName & vbCrLf & "Then click 'Login'" & vbCrLf & vbCrLf
				userConfirmText = userConfirmText & "The polar graph and narrative text will display.  You may return to the ASI website and view your results at any time.  To print the results use the 'Print' features from your browsers File > Print menu." & vbCrLf & vbCrLf
				userConfirmText = userConfirmText & "Thank you for using an Achieving Styles Instrument.  Please feel free to contact us any questions you may have." & vbCrLf & vbCrLf
				
			'	userConfirmText = userConfirmText & getAddressBlock() ' html
				userConfirmText = userConfirmText & Application("companyName") & vbCrLf
				userConfirmText = userConfirmText & "www." & Application("domainName") & vbCrLf
'				userConfirmText = userConfirmText & Application("companyAddress") & vbCrLf
'				userConfirmText = userConfirmText & Application("cityStateZip") & vbCrLf
				userConfirmText = userConfirmText & Application("phoneNum") & vbCrLf
'				userConfirmText = userConfirmText & "" & vbCrLf & vbCrLf

		end if ' rsDB.BOF and rsDB.EOF
		rsDB.Close
		
		if isNull(email) then noEmail = true
		
		Session("searchField") = "groupCode"
		Session("searchText") = groupCode

'		Send email
'		userEmailSubject = Application("companyInitials") & " " & pageTitle
		userEmailSubject = Application("companyInitials") & " Inventory Results Access"
		if not noEmail and sendEmail(email,Application("mainEmail"),userEmailSubject,userConfirmText,1) then ' functions_formatting.asp
			
'			+++++	Record this request in the leads system	
			rsDB.Open "account", recordsConn, 1, 3 ' create a new account record
			rsDB.addNew
			rsDB("activeRecord") = true
			rsDB("dateAdded") = date()
			rsDB("dateUpdated") = date()
			rsDB("accountType") = 9  ' password request
			rsDB("acceptOffers") = false
			rsDB("firstName") = firstName
			rsDB("lastName") = lastName
			rsDB("email") = email
			rsDB("password") = null
			rsDB.Update
			newID = rsDB("ID")
			rsDB.Close
				
			rsDB.Open "accountInfo", recordsConn, 1, 3 ' create a new record
			rsDB.Addnew
			rsDB("ID") = newID	
			rsDB("shipName") = checkNull("Group " & groupCode & ", ID #" & ID,50)			
			rsDB.Update
			rsDB.Close
			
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
			call sendEmail(getGroupLeaderEmail(ID),makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'			+++++	Email copy to the site admin
			call sendEmail(application("adminEmail"),makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting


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
	ID = cInt(ID)
	
	dateAdded = checkNull(Request.Form("dateAdded"),"date")
	dateUpdated = checkNull(Request.Form("dateUpdated"),"date")
	activeRecord = checkNull(Request.Form("activeRecord"),"t/f")
	personalPrivacy = checkNull(Request.Form("personalPrivacy"),"t/f")
	
	lblVersion = checkNull(Request.Form("lblVersion"),4)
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

	the45Scores = checkNull(Request.Form("the45Scores"),45)
	
	dim scores(3,10)'  0=name, 1=style score, 2=standard dev, 3=style number ID (1-9)
	for c = 1 to 9
		scores(1,c) = addZero(Request.Form("style" & c))
	next
	cMean = checkNull(Request.Form("cMean"),"num")
	
'	demog table fields
	for c = 1 to 38
		demog(c,1) = Request.Form(demog(c,0))
	next
	
'	If this is not an admin logged in, restrict group leaders to one group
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
			rsDB.Open "contact", instConn, 1, 3 ' create new record
			rsDB.AddNew
			rsDB("dateAdded") = date()
			rsDB("lblVersion") = lblVersion
			rsDB("lblTime") = Time()
			rsDB("lblLength") = 0
			rsDB.Update
			ID = rsDB("ID")
			rsDB.Close
			
			rsDB.Open "userInfo", instConn, 1, 3 ' create new record
			rsDB.AddNew
			rsDB("ID") = ID
			rsDB("whoEntered") = checkNull(session("groupName"),50)
			rsDB.Update
			rsDB.Close
			
			rsDB.Open "demog", instConn, 1, 3 ' create new record
			rsDB.AddNew
			rsDB("ID") = ID
			rsDB.Update
			rsDB.Close

			rsDB.Open "inventory_values", instConn, 1, 3 ' create new record
			rsDB.AddNew
			rsDB("ID") = ID
			rsDB.Update
			rsDB.Close	
		end if ' ID = 0
		
'		Update the record
		SQL = "SELECT contact.*,userInfo.* FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID WHERE (contact.ID = " & ID & ")"
		rsDB.Open SQL, instConn, 1, 3
	
		rsDB("dateUpdated") = date()
		rsDB("activeRecord") = activeRecord
		rsDB("personalPrivacy") = personalPrivacy
		rsDB("groupCode") = groupCode
		
		rsDB("lblDate") = lblDate
		rsDB("firstName") = firstName
		rsDB("lastName") = lastName
		
		rsDB("address") = address
		rsDB("address2") = address2	
		rsDB("city") = city		
		rsDB("state") = state
		rsDB("zip") = zip
		rsDB("country") = country
		rsDB("phoneNum") = phoneNum
		rsDB("email") = checkNull(email,50)
		
'		rsDB("userAgent") = left(Request.ServerVariables("HTTP_USER_AGENT"),50)
		
		for c = 1 to 9
			rsDB("style" & c) = scores(1,c)
		next
		rsDB("cMean") = cMean
		
		rsDB.Update
		rsDB.Close

'		+++++	Save inventory_values to the database ++++++
		SQL = "SELECT inventory_values.* FROM inventory_values WHERE ID = " & ID
		rsDB.Open SQL, instConn, 1, 3
		for c = 1 to 45
			rsDB("q" & c) = int(mid(the45Scores,c,1))
		next
		rsDB.Update
		rsDB.Close	
			
'		+++++	Save demographic data to the database ++++++
		rsDB.Open "SELECT demog.* FROM demog WHERE ID=" & ID , instConn, 1, 3			
				
		for c = 1 to 38
			fieldValue = Request.Form(demog(c,0))
			select case demog(c,2)
				case "0" ' drop down or radio form field
					if fieldValue = "0" or fieldValue = "" then fieldValue = null
				case "1" ' numeric field
					fieldValue = checkNull(fieldValue,"num")
				case "b" ' boolean  t/f
					fieldValue = checkNull(fieldValue,"t/f")
				case else
					fieldValue = checkNull(fieldValue,demog(c,2))
			end select
			
			if c = 6 and fieldValue = "9" then fieldValue = null' # of children : 0 reserved for zero, 9 = no entry

			rsDB(demog(c,0)) = fieldValue
		next
		rsDB.Update
		rsDB.Close

'		+++++	Recalculate that groups log count entries
		set rsDB2 = Server.CreateObject("ADODB.Recordset") ' call setCount()
		if newRecord then 
			if isNumeric(checkNull(groupCode,"num")) then
				rsDB.Open "SELECT info.groupCode, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.assetCount FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE groupCode=" & groupCode, logConn,1,3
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
			SQL = "SELECT stats.* FROM stats WHERE ID=1"
			rsDB.Open SQL,statsConn,1,3
			if not rsDB.BOF and not rsDB.EOF then
				currentDate = rsDB("currentDate")
				rsDB("totalRecord2") = rsDB("totalRecord2") + 1
				rsDB.Update

				SQL = "SELECT record2 FROM monthlyData WHERE statDate=#" & month(currentDate) & "/1/" & year(currentDate) & "#"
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
			
			for c = 1 to 38
				Response.Write("<input type='hidden' name='" & demog(c,0) & "' value=""" & demog(c,1) & """>" & chr(10))
			next
		
'			++++	Incomplete
'			Add styles, cMean and demographics
			Response.Write("<noscript><input type='submit' value='Error - return to the form' id='submit1' name='submit1'></form></body></html>" & chr(10))
			Response.flush
	end if ' eCode <> ""
%>