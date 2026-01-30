<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	task = Request.form("task") ' linkAccount
	
'	+++++	Define page vars
	frameName = "customers"

	set rsDB = Server.CreateObject("ADODB.RecordSet")

	if Request.QueryString("task") = "remove" then ' remove selected customer(s)
		for c = 1 to Request.Form.Count'  Search form for records to delete
			ID = Request.Form.Item(c)
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0 then ' de-activate account - keep record
'				Response.Write("ID=" & ID )
				rsDB.Open "UPDATE account SET activeRecord=false WHERE ID=" & ID, recordsConn, 3, 1
'				Cascade delete related tables: accountInfo, commentOnly
				delCount = delCount + 1
			end if
		next
		Set rsDB = Nothing
		Response.Redirect( frameName & ".asp?msgCode=4&search=hold&delCount=" & delCount )
	end if ' task = "remove"

	ID = Request.QueryString("ID") ' 0 if a new record
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	
	activeRecord = checkNull(Request.Form("activeRecord"),"t/f")
	dateAdded = checkNull(Request.Form("dateAdded"),"date")
	if isNull(dateAdded) then dateAdded = date()
	
	firstName = checkNull(capFirst(Request.Form("firstName")),30)
	lastName = checkNull(capFirst(Request.Form("lastName")),30)
	email = checkNull(Request.Form("email"),50)
	password = replace(Request.Form("password"),chr(34),"-")
	password = checkNull(password,20)
		
	acceptOffers = checkNull(Request.Form("acceptOffers"),"t/f")
'	acceptNotices = checkNull(Request.Form("acceptNotices"),"t/f")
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
	billCountry = checkNull(Request.Form("billCountry"),"int")
	
	sameShip = checkNull(Request.Form("sameShip"),"t/f")
	companyName = checkNull(capFirst(Request.Form("companyName")),50)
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
			shipCountry = checkNull(Request.Form("shipCountry"),"int")
	end if

	accountNotes = checkNull(Request.Form("accountNotes"),"memo") ' do not clip accountNotes before sending email - clip to 250 before saving to the db
		
'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = "" ' multiple message system
	if isNull(session("howLearnedAbout")) then eCode = "9"
	
	if len(accountNotes) > 250 then
		eCode = eCode & "8" ' text too long
		eCodeInfo = len(accountNotes)
	end if
	
	SQL = "SELECT account.ID FROM account WHERE email = '" & email & "' AND password = '" & password & "'"
	rsDB.Open SQL,recordsConn,1,3 ' duplicate password check
	if not rsDB.BOF and not rsDB.EOF then ' matching account found
		if ID = 0 then ' new account - password not acceptable
			eCode = eCode & "5"
			else
				if int(ID) <> int(rsDB("ID")) then ' not this users account - password not acceptable
					eCode = eCode & "5"
				end if
		end if
	end if
	rsDB.Close
	
	if session("webMasterAccess") then
		if notValid(password,1) then eCode = eCode & "4"
		else
			if notValid(password,6) then eCode = eCode & "4"
	end if
		
	if isNull(parseEmail(email)) then eCode = eCode & "3" ' not valid format
	
	if notValid(lastName,1) then eCode = eCode & "2"
	if notValid(firstName,1) then eCode = eCode & "1"
	
'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++

'	Save account info to the database
	if eCode = "" then ' no errors
		if ID = 0 then ' new record
			newRecord = true
			rsDB.CursorLocation = 3
			rsDB.Open "account", recordsConn, 1, 3 ' create a new account record
			rsDB.Addnew
			rsDB("dateAdded") = date()
			rsDB("accountType") = 1 ' 1=customer, 2=group leader
			rsDB.Update
			ID = rsDB("ID")
			rsDB.Close
			
			rsDB.Open "accountInfo", recordsConn, 1, 3 ' create a new accountInfo record
			rsDB.Addnew
			rsDB("ID") = ID
			rsDB.Update
			rsDB.Close
		end if

'		Update the account record 
'		rsDB.Open "SELECT account.*, accountInfo.* FROM account INNER JOIN accountInfo ON account.ID = accountInfo.ID WHERE account.ID = " & ID, recordsConn, 1, 3
		rsDB.Open "SELECT account.*, accountInfo.*, accountInfoPros.* FROM (account INNER JOIN accountInfo ON account.ID=accountInfo.ID) LEFT JOIN accountInfoPros ON account.ID=accountInfoPros.ID WHERE account.ID = " & ID, recordsConn, 1, 3
		rsDB("activeRecord") = activeRecord
		rsDB("dateUpdated") = date()
		rsDB("firstName") = firstName
		
		rsDB("firstName") = firstName
		rsDB("lastName") = lastName
		rsDB("email") = email
		rsDB("password") = password
		rsDB("acceptOffers") = acceptOffers
	'	rsDB("acceptNotices") = acceptNotices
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
		
		rsDB("sameShip") = sameShip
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

'		accountNotes stored in their own table
		call saveAccountNotes(ID,accountNotes) ' ssi/functions_formatting
		
'	'	Pro Organization info stored in their own table (accountInfoPros)
	'	call saveProInfo(ID,proOrg,proID,dirName,dirPhone,dirEmail) ' ssi/functions_formatting
	
		if Session("searchField") = "" then
			Session("searchField") = "fullName"
			Session("searchText") = lastName
		end if
		
		if ID = 0 then
			Session("searchField") = "fullName"
			Session("searchText") = lastName
		end if
		
		
	'	if cStr(ID) = cStr(session("memberID")) then ' only update session("memberName") if this account is linked
	'		session("memberName") = session("firstName") & " " & session("lastName")
	'	end if

		if newRecord then Response.Redirect( frameName & ".asp?msgCode=3&search=hold")' new record added
		Response.Redirect( frameName & ".asp?msgCode=2&search=hold")' record updated
		
		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body style='margin-top:10px;' background='../images/background.gif' onLoad='document.forms[0].submit();'>" & chr(10))
			Response.Write("<div align='center' style='background: url(../images/banner_admin.gif) no-repeat center top;'><br><img src='../images/spacer.gif' width='2' height='1000'></div>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_edit.asp?ID=" & ID & "&eCode=" & eCode & "' id=form1 name=form1>" & chr(10))
			Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='firstName' value=""" & firstName & """>" & chr(10))
			Response.Write("<input type='hidden' name='lastName' value=""" & lastName & """>" & chr(10))
			Response.Write("<input type='hidden' name='email' value=""" & email & """>" & chr(10))
			Response.Write("<input type='hidden' name='password' value=""" & password & """>" & chr(10))
			Response.Write("<input type='hidden' name='acceptOffers' value=""" & acceptOffers & """>" & chr(10))
		'	Response.Write("<input type='hidden' name='acceptNotices' value=""" & acceptNotices & """>" & chr(10))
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
			
			Response.Write("<input type='hidden' name='accountNotes' value=""" & accountNotes & """>" & chr(10))
			
			Response.Write("<noscript><input type='submit' class='submit' value='Validation error - Click here to return to the form' id='submit1' name='submit1'></noscript>" & chr(10))
			Response.Write("</form></body></html>" & chr(10))
			Response.flush
	end if ' eCode <> ""
	
	set rsDB = Nothing
%>