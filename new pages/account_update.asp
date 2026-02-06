<%                                                                 
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	
%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	frameName = "account"
	
	ID = Request.QueryString("ID") ' 0 if a new record
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=5")
	
	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	activeRecord = checkNull(Request.Form("activeRecord"),"t/f")
	dateAdded = checkNull(Request.Form("dateAdded"),"date")
	if isNull(dateAdded) then dateAdded = date()
	
	accountType = checkNull(Request.Form("accountType"),"int")
'	proCatID = checkNull(Request.Form("proCatID"),"int")
	
	firstName = checkNull(capFirst(Request.Form("firstName")),30)
	lastName = checkNull(capFirst(Request.Form("lastName")),30)
	email = checkNull(Request.Form("email"),50)
	
	password = replace(Request.Form("password"),chr(34),"-")
	password = checkNull(password,20)
	password2 = checkNull(Request.Form("password2"),20)
			
	acceptOffers = checkNull(Request.Form("acceptOffers"),"t/f")
'	acceptNotices = checkNull(Request.Form("acceptNotices"),"t/f")
	howLearnedAbout = checkNull(Request.Form("howLearnedAbout"),"int")	
	
	phoneNum = checkNull(parsePhoneNum(Request.Form("phoneNum")),30)
'	phoneNumCell = checkNull(parsePhoneNum(Request.Form("phoneNumCell")),30)
	faxNum = checkNull(parsePhoneNum(Request.Form("faxNum")),30)
	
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

'	accountNotes = checkNull(Request.Form("accountNotes"),"memo") ' do not clip accountNotes before sending email - clip to 250 before saving to the db
'	Customers do not view or access the accountNotes field

'	proOrg = checkNull(Request.Form("proOrg"),20) ' PS specific
'	proID = checkNull(Request.Form("proID"),15) ' PS specific
'	dirName = checkNull(capFirst(Request.Form("dirName")),50) ' PS specific
'	dirPhone = checkNull(parsePhoneNum(Request.Form("dirPhone")),30) ' PS specific
'	dirEmail = checkNull(Request.Form("dirEmail"),50) ' PS specific
	
'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = 0
	
	if application("shipInternational") then ' check country if needed
		if notValid(shipCountry,1) then eCode = 24
	end if
	if notValid(shipZip,2) then	eCode = 23
	if notValid(shipState,2) then eCode = 22
	if notValid(shipCity,1) then eCode = 21
	if notValid(shipAdd,1) then	eCode = 20
	if notValid(shipName,2) then eCode = 25
	
	if application("shipInternational") then ' check country if needed
		if notValid(billCountry,1) then eCode = 14
	end if	
	if notValid(billZip,2) then	eCode = 13
	if notValid(billState,2) then eCode = 12
	if notValid(billCity,1) then eCode = 11
	if notValid(billAdd,1) then	eCode = 10
	if isNull(howLearnedAbout) then eCode = 15
	
	if notValid(phoneNum,10) then eCode = 9
	
	SQL = "SELECT account.ID FROM account WHERE email = '" & email & "' AND password = '" & password & "'"
	rsDB.Open SQL,recordsConn,1,3 ' duplicate password check
	if not rsDB.BOF and not rsDB.EOF then ' matching account found
		if ID = 0 then ' new account - password not acceptable
			eCode = 8
			else
				if int(ID) <> int(rsDB("ID")) then ' not this users account - password not acceptable
					eCode = 8
				end if
		end if
	end if
	rsDB.Close
		
	if password <> password2 then eCode = 7 ' will not catch a null
	if notValid(password2,6) then eCode = 7
	if notValid(password,6) then eCode = 6
		
	if isNull(parseEmail(email)) then eCode = 5 ' not valid format
	if notValid(email,1) then eCode = 4

	if notValid(lastName,1) then eCode = 3
	if notValid(firstName,1) then eCode = 1

'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++

'	Save account info to the database
	if eCode = 0 then ' no errors
		if ID = 0 then ' new record, can only be a customer, not a research member
			newRecord = true
                       	rsDB.CursorLocation = 3
			rsDB.Open "account", recordsConn, 1, 3 ' create a new account record
			rsDB.addNew
			rsDB("dateAdded") = date()
			rsDB("activeRecord") = true
			rsDB("accountType") = 1 ' 0=??,1=customers,2=group leaders,3=seminar requests,4=book orders, 5=online ASI, 6=online OASI, 7=online ASSET, 8=group setup request, 9=Results Password Request
			rsDB.Update
			ID = rsDB("ID")
			rsDB.Close
			
			rsDB.Open "accountInfo", recordsConn, 1, 3 ' create a new accountInfo record
			rsDB.addNew
			rsDB("ID") = ID
			rsDB.Update
			rsDB.Close

'			Log the new member in
			session("memberID") = ID
			session("memberAccess") = true
'			session("memberName") = "" ' set later
			session("accountType") = 1 ' customer
'			session("proForm") = false
			
		end if

'		Update the account record
		rsDB.Open "SELECT account.* FROM account WHERE account.ID = " & ID, recordsConn, 1, 3
		rsDB("dateUpdated") = date()
'		rsDB("activeRecord") = activeRecord ' Always active to access this page
		
'		rsDB("proCatID") = proCatID
		
		rsDB("firstName") = firstName
		rsDB("lastName") = lastName
		rsDB("email") = email
		rsDB("password") = password
		rsDB("acceptOffers") = acceptOffers
	'	rsDB("acceptNotices") = acceptNotices
		rsDB.Update
		rsDB.Close

		rsDB.Open "SELECT accountInfo.* FROM  accountInfo  WHERE accountInfo.ID = " & ID, recordsConn, 1, 3

		rsDB("howLearnedAbout") = howLearnedAbout		
		rsDB("phoneNum") = phoneNum
	'	rsDB("phoneNumCell") = phoneNumCell
		rsDB("faxNum") = faxNum
		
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

'		Not used for customers????
'		accountNotes stored in their own table
		call saveAccountNotes(ID,accountNotes) ' ssi/functions_formatting

		set rsDB = Nothing

'		Reset name in case it was updated
		session("memberName") = firstName & " " & lastName
		
		if Session("cartItem") > 0 then Response.Redirect("cart_order_shipping_edit.asp") ' proceed with checkout
		Response.Redirect( frameName & ".asp?msgCode=1")' record updated
		
		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body style='margin-top:10px;' background='../images/background.gif' onLoad='document.forms[0].submit();'>" & chr(10))
			Response.Write("<div align='center' style='background: url(../images/banner_admin.gif) no-repeat center top;'><br><img src='../images/spacer.gif' width='2' height='1000'></div>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_edit.asp?ID=" & ID & "&eCode=" & eCode & "' id='form1' name='form1'>" & chr(10))
			Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
			Response.Write("<input type='hidden' name='accountType' value=""" & accountType & """>" & chr(10))
'			Response.Write("<input type='hidden' name='proCatID' value=""" & proCatID & """>" & chr(10))
			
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
			
			Response.Write("<noscript><input type='submit' class='submit' class='submit' value='Validation error - Click here to return to the form' id='submit1' name='submit1'></noscript>" & chr(10))
			Response.Write("</form></body></html>" & chr(10))
			Response.flush
	end if ' eCode
%>