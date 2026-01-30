<%
'	Phase 8.0 10/12/2005 : rev1 3/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
'	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

<%	
'	+++++	Define page vars
	frameName = "leaders"

	set rsDB = Server.CreateObject("ADODB.RecordSet")

	if Request.QueryString("task") = "remove" then ' remove selected record(s)
		for c = 1 to Request.Form.Count '  Search form for records to delete
			ID = Request.Form.Item(c)
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0 then ' de-activate account - keep record
				rsDB.Open "UPDATE records.account SET activeRecord=0 WHERE ID=" & ID, recordsConn, 3, 1
'				Cascade delete related tables: accountInfo, commentOnly
				delCount = delCount + 1
			end if
		next
		Set rsDB = Nothing
		Response.Redirect( frameName & ".asp?msgCode=4&search=hold&delCount=" & delCount & "&accountType=" & Request.querystring("accountType") )
	end if ' task = "remove"
	
	ID = Request.QueryString("ID") ' 0 if a new record
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold&accountType=" & accountType)
	
	accountLockout = Request.Form("accountLockout")
	if accountLockout <> "1" then
		lockoutDate = Null
		lockoutCode = ""
		lockoutCodeDate = Null
		login_attempts = 0
	end if
	
	activeRecord = checkNull(Request.Form("activeRecord"),"0/1")
	dateAdded = checkNull(Request.Form("dateAdded"),"date")
	if isNull(dateAdded) then dateAdded = date()
	
	firstName = checkNull(capFirst(Request.Form("firstName")),30)
	lastName = checkNull(capFirst(Request.Form("lastName")),30)
	email = checkNull(Request.Form("email"),50)
'	password = replace(Request.Form("password"),chr(34),"-")
'	password = checkNull(password,20)
	acceptOffers = checkNull(Request.Form("acceptOffers"),"0/1")
	acceptNotices = checkNull(Request.Form("acceptNotices"),"0/1")
	howLearnedAbout = checkNull(Request.Form("howLearnedAbout"),"int")
	
	phoneNum = checkNull(parsePhoneNum(Request.Form("phoneNum")),30)
'	phoneNumCell = checkNull(parsePhoneNum(Request.Form("phoneNumCell")),30)
	faxNum = checkNull(parsePhoneNum(Request.Form("faxNum")),30)
	termsID = checkNull(Request.Form("termsID"),"int")
	
	billAdd = checkNull(Request.Form("billAdd"),50)
	billAdd2 = checkNull(Request.Form("billAdd2"),50)
	billCity = checkNull(capFirst(Request.Form("billCity")),30)
	billState = checkNull(parseState(Request.Form("billState")),30)
	billZip = checkNull(Request.Form("billZip"),20)
	billCountry = checkNull(Request.Form("billCountry"),20)
	
	sameShip = checkNull(Request.Form("sameShip"),"0/1")
	companyName = checkNull(Request.Form("companyName"),50)
'	companyName = checkNull(capFirst(Request.Form("companyName")),50)
	if sameShip then
		shipName = firstName & " " & lastName
		shipAdd = billAdd
		shipAdd2 = billAdd2
		shipCity = billCity
		shipState = billState
		shipZip = billZip
		shipCountry = billCountry
		else
			shipName = checkNull(capFirst(Request.Form("shipName")),50)
			shipAdd = checkNull(Request.Form("shipAdd"),50)
			shipAdd2 = checkNull(Request.Form("shipAdd2"),50)
			shipCity = checkNull(capFirst(Request.Form("shipCity")),30)
			shipState = checkNull(parseState(Request.Form("shipState")),30)
			shipZip = checkNull(Request.Form("shipZip"),20)
			shipCountry = checkNull(capFirst(Request.Form("shipCountry")),"int")
	end if

	seminarFileAccess = checkNull(Request.Form("seminarFileAccess"),255)
	seminarType = checkNull(Request.Form("seminarType"),20)

	acceptSubs = checkNull(Request.Form("acceptSubs"),"0/1")
	'orderTypeID = checkNull(Request.Form("orderTypeID"),"int")
	
	accountNotes = checkNull(Request.Form("accountNotes"),"memo") ' do not clip comments before sending email - clip to 250 before saving to the db
		
'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = 0 ' single message system
'	if isNull(howLearnedAbout) then eCode = 9

	if len(accountNotes) > 250 then
		eCode = 8 ' text too long
		eCodeInfo = len(accountNotes)
	end if
	
'	if not isNull(mailbox) then ' check mailbox format
'		mailbox = trim(mailbox) ' remove leading and trailing space characters
'		if isNull(parseEmail(mailbox & "@" & application("domainName"))) then eCode = 6
'	end if
	
'	SQL = "SELECT franchiseeInfo.mailbox FROM franchiseeInfo WHERE mailbox = '" & mailbox & "'"
'	rsDB.Open SQL,recordsConn,1,3
'	if not rsDB.BOF and not rsDB.EOF then ' matching account found - can't use
'		if ID = 0 then eCode = 7				
'	end if
'	rsDB.Close

'	if not isNull(publicEmail) then ' check publicEmail format
'		if isNull(parseEmail(publicEmail)) then eCode = 11
'	end if
	
	'do not check for required fields on records added prior to 2000
	if datediff("d", "12/31/1999", dateAdded) > 0 then 'record added after 12/31/1999

'	Added 2015/19/02 by MC
'	All password related functions have been removed from Admin Area.  Users may submit a password reset via login page
'	Admins will no longer create passwords for Group Leaders, rather, Groups Leaders will be required to choose one upon login
'		SQL = "SELECT account.ID FROM account WHERE email = '" & email & "' AND password = '" & password & "'"
'		rsDB.Open SQL,recordsConn,1,3 ' duplicate password check
'		if not rsDB.BOF and not rsDB.EOF then ' matching account found
'			if ID = 0 then ' new account - password not acceptable
'				eCode = 5
'				else
'					if int(ID) <> int(rsDB("ID")) then ' not this users account - password not acceptable
'						eCode = 5
'					end if
'			end if
'		end if
'		rsDB.Close


		' When adding/updating a group leader, check that email is unique and does not already exist for an existing/another group leader   M.C. 2015/23/02
		SQL = "SELECT account.ID FROM records.account WHERE email = '" & email & "' AND accountType = 2 AND ID <> " & ID & " AND activeRecord = 1"
		rsDB.CursorLocation = 3
		rsDB.Open SQL,recordsConn,1,3 ' unique email check
		totalRecords = rsDB.RecordCount
		if totalRecords >= 1 then ' email is not unique, not acceptable
			eCode = 12
			else ' email is unique, ok to proceed
		end if
		rsDB.Close

		
'		if session("webMasterAccess") then
'			if notValid(password,1) then eCode = 4
'			else
'				if notValid(password,6) then eCode = 4
'		end if
		
		if isNull(parseEmail(email)) then eCode = 3 ' not valid format
		
		if notValid(lastName,1) then eCode = 2
		if notValid(firstName,1) then eCode = 1
		'if not isNumeric(orderTypeID) or orderTypeID = "" or orderTypeID = 0 then eCode = 10
	else
		if notValid(lastName,1) then eCode = 2 'need to have last name no matter what
	end if

'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++

'	Save account info to the database
	if eCode = 0 then ' no errors
		if ID = 0 then ' new record
			newRecord = true
			rsDB.CursorLocation = 3
			rsDB.Open "records.account", recordsConn, 1, 3 ' create a new account record
			rsDB.addNew
			fillDefaultValueTinyInt(rsDB)
			rsDB("dateAdded") = date()
			rsDB("accountType") = 2 '  1=customer, 2=group leader
			rsDB("activeRecord") = 1
			rsDB("acceptOffers") = 1
			rsDB.Update
			ID = rsDB("ID")
			rsDB.Close
		
			rsDB.Open "records.accountInfo", recordsConn, 1, 3 ' create a new accountInfo record
			rsDB.Addnew
			fillDefaultValueTinyInt(rsDB)
			rsDB("ID") = ID
			rsDB.Update
			rsDB.Close
		
		end if ' ID = 0	

'		Check to see if a groupInfo record exists for this account		
		rsDB.Open "SELECT groupInfo.ID FROM records.groupInfo WHERE ID=" & ID, recordsConn,1,3
		if rsDB.BOF and rsDB.EOF then ' no record - create a new one
			rsDB.close
			rsDB.Open "records.groupInfo", recordsConn, 1, 3
			rsDB.addNew
			fillDefaultValueTinyInt(rsDB)
			rsDB("ID") = ID
			rsDB("acceptSubs") = 1
			rsDB("certifiedTrainer") = 1
			rsDB("resultsAccess") = 0
			rsDB("starterKit") = 0
			rsDB.Update
		end if
		rsDB.Close

'		Update the account record 
	'	rsDB.Open "SELECT account.*, accountInfo.*,  FROM account INNER JOIN accountInfo ON account.ID = accountInfo.ID WHERE account.ID = " & ID, recordsConn, 1, 3
		rsDB.Open "SELECT account.* FROM records.account WHERE ID=" & ID, recordsConn, 1, 3
			
		rsDB("lockout") = BoolToInt(accountLockout)
		rsDB("lockoutDate") = lockoutDate
		rsDB("lockoutCode") = lockoutCode
		rsDB("lockoutCodeDate") = lockoutCodeDate
		rsDB("login_attempts") = login_attempts

		rsDB("activeRecord") = activeRecord
		rsDB("dateUpdated") = date()

		rsDB("firstName") = firstName
		rsDB("lastName") = lastName
		rsDB("email") = email
'		rsDB("password") = password
		rsDB("acceptOffers") = acceptOffers
		rsDB("acceptNotices") = acceptNotices
		rsDB("seminarFileAccess") = seminarFileAccess 
		rsDB("seminarType") = seminarType
		rsDB.Update
		rsDB.Close

		rsDB.Open "SELECT accountInfo.* FROM records.accountInfo WHERE ID=" & ID, recordsConn, 1, 3
		rsDB("howLearnedAbout") = howLearnedAbout
		
		rsDB("phoneNum") = phoneNum
	'	rsDB("phoneNumCell") = phoneNumCell
		rsDB("faxNum") = faxNum
		rsDB("termsID") = termsID
		
		rsDB("billAdd") = billAdd
		rsDB("billAdd2") = billAdd2
		rsDB("billCity") = billCity
		rsDB("billState") = billState
		rsDB("billZip") = billZip
		rsDB("billCountry") = billCountry ' country code
		
		rsDB("sameShip") = BoolToInt(sameShip)
		rsDB("companyName") = companyName
		rsDB("shipName") = shipName
		
		rsDB("shipAdd") = shipAdd
		rsDB("shipAdd2") = shipAdd2
		rsDB("shipCity") = shipCity
		rsDB("shipState") = shipState
		rsDB("shipZip") = shipZip
		rsDB("shipCountry") = shipCountry ' country code


		rsDB.Update
		rsDB.Close

'		groupInfo table
		rsDB.Open "SELECT groupInfo.* FROM records.groupInfo WHERE ID=" & ID, recordsConn, 1, 3
		rsDB("acceptSubs") = BoolToInt(acceptSubs)
		'rsDB("orderTypeID") = orderTypeID
		
		rsDB.Update
		rsDB.Close
		
'		accountNotes stored in their own table
		call saveAccountNotes(ID,accountNotes) ' ssi/functions_formatting
		
		set rsDB = Nothing

		if Session("searchField") = "" then
			Session("searchField") = "fullName"
		end if
		Session("searchText") = lastName
		
		if newRecord then Response.Redirect( frameName & ".asp?msgCode=3&search=hold&accountType=" & accountType) ' new record added
		Response.Redirect( frameName & ".asp?msgCode=2&search=hold&accountType=" & accountType) ' record updated

		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body onLoad='document.forms[0].submit();'>" & chr(10))
			Response.Write("<div align='center'><center><table border='0' cellpadding='0' width='600' height='800'><tr><td align='center' valign='top' width='600' height='800'><a href='../index.asp' name='pageTop'><img src='../images/banner_admin.gif' border='0'></a><br>&nbsp;</td></tr></table></center></div><p>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_edit.asp?ID=" & ID & "&eCode=" & eCode & "' id=form1 name=form1>" & chr(10))
			Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
			Response.Write("<input type='hidden' name='accountLockout' value=""" & accountLockout & """>" & chr(10))
		'	Response.Write("<input type='hidden' name='accountType' value=""" & accountType & """>" & chr(10))
		'	Response.Write("<input type='hidden' name='createStoreWebsite' value=""" & createStoreWebsite & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='firstName' value=""" & firstName & """>" & chr(10))
			Response.Write("<input type='hidden' name='lastName' value=""" & lastName & """>" & chr(10))
			Response.Write("<input type='hidden' name='email' value=""" & email & """>" & chr(10))
'			Response.Write("<input type='hidden' name='password' value=""" & password & """>" & chr(10))
			Response.Write("<input type='hidden' name='acceptOffers' value=""" & acceptOffers & """>" & chr(10))
			Response.Write("<input type='hidden' name='acceptNotices' value=""" & acceptNotices & """>" & chr(10))
			Response.Write("<input type='hidden' name='howLearnedAbout' value=""" & howLearnedAbout & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='phoneNum' value=""" & phoneNum & """>" & chr(10))
	'		Response.Write("<input type='hidden' name='phoneNumCell' value=""" & phoneNumCell & """>" & chr(10))
			Response.Write("<input type='hidden' name='faxNum' value=""" & faxNum & """>" & chr(10))
			Response.Write("<input type='hidden' name='termsID' value=""" & termsID & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='billAdd' value=""" & billAdd & """>" & chr(10))
			Response.Write("<input type='hidden' name='billAdd2' value=""" & billAdd2 & """>" & chr(10))
			Response.Write("<input type='hidden' name='billCity' value=""" & billCity & """>" & chr(10))
			Response.Write("<input type='hidden' name='billState' value=""" & billState & """>" & chr(10))
			Response.Write("<input type='hidden' name='billZip' value=""" & billZip & """>" & chr(10))
			Response.Write("<input type='hidden' name='billCountry' value=""" & billCountry & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='sameShip' value=""" & sameShip & """>" & chr(10))
			Response.Write("<input type='hidden' name='companyName' value=""" & companyName & """>" & chr(10))
			Response.Write("<input type='hidden' name='shipName' value=""" & shipName & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='shipAdd' value=""" & shipAdd & """>" & chr(10))
			Response.Write("<input type='hidden' name='shipAdd2' value=""" & shipAdd2 & """>" & chr(10))
			Response.Write("<input type='hidden' name='shipCity' value=""" & shipCity & """>" & chr(10))
			Response.Write("<input type='hidden' name='shipState' value=""" & shipState & """>" & chr(10))
			Response.Write("<input type='hidden' name='shipZip' value=""" & shipZip & """>" & chr(10))
			Response.Write("<input type='hidden' name='shipCountry' value=""" & shipCountry & """>" & chr(10))

			Response.Write("<input type='hidden' name='seminarFileAccess' value=""" & seminarFileAccess & """>" & chr(10))
			Response.Write("<input type='hidden' name='seminarType' value=""" & seminarType & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='accountNotes' value=""" & accountNotes & """>" & chr(10))

			Response.Write("<input type='hidden' name='acceptSubs' value=""" & acceptSubs & """>" & chr(10))
			'Response.Write("<input type='hidden' name='orderTypeID' value=""" & orderTypeID & """>" & chr(10))
			
			Response.Write("<noscript><input type='submit' value='Error - return to the form' id='submit1' name='submit1'></noscript>" & chr(10))
			Response.Write("</form></body></html>" & chr(10))
			Response.flush
	end if ' eCode <> ""
%>