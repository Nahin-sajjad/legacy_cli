<%
'	4/30/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 2.0 5/10/2006

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	frameName = "leads"

	set rsDB = Server.CreateObject("ADODB.RecordSet")

	if Request.QueryString("task") = "remove" then ' remove selected item(s)
		for c = 1 to Request.Form.Count'  Search form for records to delete
			ID = Request.Form.Item(c)
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0  then
'				Set up db to cascade delete accountInfo, requestInfo, and leadInfo tables
'				Do not delete orderDetails records from deleted accounts
'				rsDB.Open "DELETE FROM account WHERE ID=" & ID, recordsConn, 0, 1
				rsDB.Open "UPDATE records.account SET activeRecord=0 WHERE ID=" & ID, recordsConn, 0, 1
				delCount = delCount + 1
			end if
		next
		Set rsDB = Nothing
		Response.Redirect( frameName & ".asp?msgCode=4&search=hold&delCount=" & delCount )
	end if' task = "remove"
	
	ID = Request.QueryString("ID") ' 0 if a new record
	if ID = "" then Response.Redirect( frameName & ".asp?msgCode=1&search=hold")
	
	activeRecord = checkNull(Request.Form("activeRecord"),"t/f")
	dateAdded = checkNull(Request.Form("dateAdded"),"date")
	if isNull(dateAdded) then dateAdded = date()
		
	accountType = checkNull(Request.Form("accountType"),"int")
	firstName = checkNull(capFirst(Request.Form("firstName")),30)
	lastName = checkNull(capFirst(Request.Form("lastName")),30)
	email = checkNull(Request.Form("email"),50)
	password = replace(Request.Form("password"),chr(34),"-")
	password = checkNull(password,20)
	acceptOffers = checkNull(Request.Form("acceptOffers"),"t/f")
	
	workPhone = checkNull(parsePhoneNum(Request.Form("workPhone")),30)
	phoneNum = checkNull(parsePhoneNum(Request.Form("phoneNum")),30)
'	bestCallTime = checkNull(Request.Form("bestCallTime"),15)
	faxNum = checkNull(parsePhoneNum(Request.Form("faxNum")),30)
	howLearnedAbout = checkNull(Request.Form("howLearnedAbout"),"int")
		
	billAdd = checkNull(Request.Form("billAdd"),50)
	billAdd2 = checkNull(Request.Form("billAdd2"),50)
	billCity = checkNull(capFirst(Request.Form("billCity")),30)
	billState = checkNull(parseState(Request.Form("billState")),30)
	billZip = checkNull(Request.Form("billZip"),20)
	billCountry = checkNull(Request.Form("billCountry"),20)
	
	accountNotes = checkNull(Request.Form("accountNotes"),"memo") ' do not clip comments before sending email - clip to 250 before saving to the db

'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = "" ' multiple message system
	
	if len(accountNotes) > 250 then
		eCode = eCode & "8" ' text too long
		eCodeInfo = len(accountNotes)
	end if
		
	if isNull(howLearnedAbout) then eCode = eCode & "6"
	
'	SQL = "SELECT account.ID FROM account WHERE email = '" & email & "' AND password = '" & password & "'"
'	rsDB.Open SQL,recordsConn,1,3 ' duplicate password check
'	if not rsDB.BOF and not rsDB.EOF then ' matching account found
'		if ID = 0 then ' new account - password not acceptable
'			eCode = eCode & "5"
'			else
'				if int(ID) <> int(rsDB("ID")) then ' not this users account - password not acceptable
'					eCode = eCode & "5"
'				end if
'		end if
'	end if
'	rsDB.Close
	
'	if session("webMasterAccess") then
'		if notValid(password,1) then eCode = eCode & "4"
'		else
'			if notValid(password,6) then eCode = eCode & "4"
'	end if
	
	if not isNull(email) then
		if isNull(parseEmail(email)) then eCode = eCode & "3" ' not valid format
	end if
	
	if notValid(lastName,1) then eCode = eCode & "2"
	if notValid(firstName,1) then eCode = eCode & "1"
'	if notValid(companyName,2) then eCode = eCode & "0"
	if isNull(accountType) or accountType < 4 then eCode = eCode & "7"

'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++


'	Save info to the database
	if eCode = "" then 'no errors
		if ID = 0 then '  new record
			newRecord = true
			rsDB.CursorLocation = 3
			rsDB.Open "account", recordsConn, 1, 3 ' create a new account record
			rsDB.addNew
			fillDefaultValueTinyInt(rsDB)
			rsDB("accountType") = accountType
			rsDB.Update
			ID = rsDB("ID")
			rsDB.Close
		
			rsDB.Open "accountInfo", recordsConn, 1, 3 ' create a new accountInfo record
			rsDB.Addnew
			fillDefaultValueTinyInt(rsDB)
			rsDB("ID") = ID
			rsDB.Update
			rsDB.Close
		end if

'		Update the record 
		rsDB.Open "SELECT account.* FROM account WHERE account.ID=" & ID, recordsConn, 1, 3
		rsDB("activeRecord") = BoolToInt(activeRecord)
		rsDB("dateAdded") = dateAdded
		rsDB("dateUpdated") = date()
		
		rsDB("accountType") = accountType ' webMaster can always change
		rsDB("firstName") = firstName
		rsDB("lastName") = lastName
		rsDB("email") = email
		rsDB("password") = password
		rsDB("acceptOffers") = BoolToInt(acceptOffers)
		rsDB.Update
		rsDB.Close

		rsDB.Open "SELECT accountInfo.* FROM accountInfo WHERE accountInfo.ID=" & ID, recordsConn, 1, 3		
		rsDB("companyName") = companyName
		rsDB("workPhone") = workPhone
		rsDB("phoneNum") = phoneNum
	'	rsDB("bestCallTime") = bestCallTime
		rsDB("faxNum") = faxNum
		rsDB("howLearnedAbout") = howLearnedAbout
		
		rsDB("billAdd") = billAdd
		rsDB("billAdd2") = billAdd2
		rsDB("billCity") = billCity
		rsDB("billState") = billState
		rsDB("billZip") = billZip
		rsDB("billCountry") = billCountry ' country code
				
		rsDB.Update
		rsDB.Close
		
'		accountNotes stored in their own table
		call saveAccountNotes(ID,accountNotes) ' ssi/functions_formatting
			
		set rsDB = Nothing
		
		if Session("searchField") = "" or isNull(Session("searchField")) then
			Session("searchField") = "fullName"
			Session("searchText") = lastName
		end if
		
		if newRecord then Response.Redirect( frameName & ".asp?msgCode=3&search=hold")' new record added
		Response.Redirect( frameName & ".asp?msgCode=2&search=hold")' record updated

		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body onLoad='document.forms[0].submit();'>" & chr(10))
			Response.Write("<div align='center'><center><table border='0' cellpadding='0' width='600' height='800'><tr><td align='center' valign='top' width='600' height='800'><a href='../index.asp' name='pageTop'><img src='../images/banner_admin.gif' border='0'></a><br>&nbsp;</td></tr></table></center></div><p>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_edit.asp?ID=" & ID & "&eCode=" & eCode & "' id=form1 name=form1>" & chr(10))
			Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='accountType' value=""" & accountType & """>" & chr(10))
			Response.Write("<input type='hidden' name='firstName' value=""" & firstName & """>" & chr(10))
			Response.Write("<input type='hidden' name='lastName' value=""" & lastName & """>" & chr(10))
			Response.Write("<input type='hidden' name='companyName' value=""" & companyName & """>" & chr(10))
			Response.Write("<input type='hidden' name='email' value=""" & email & """>" & chr(10))
			Response.Write("<input type='hidden' name='password' value=""" & password & """>" & chr(10))
			Response.Write("<input type='hidden' name='acceptOffers' value=""" & acceptOffers & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='billAdd' value=""" & billAdd & """>" & chr(10))
			Response.Write("<input type='hidden' name='billAdd2' value=""" & billAdd2 & """>" & chr(10))
			Response.Write("<input type='hidden' name='billCity' value=""" & billCity & """>" & chr(10))
			Response.Write("<input type='hidden' name='billState' value=""" & billState & """>" & chr(10))
			Response.Write("<input type='hidden' name='billZip' value=""" & billZip & """>" & chr(10))
			Response.Write("<input type='hidden' name='billCountry' value=""" & billCountry & """>" & chr(10))
					
			Response.Write("<input type='hidden' name='workPhone' value=""" & workPhone & """>" & chr(10))
			Response.Write("<input type='hidden' name='phoneNum' value=""" & phoneNum & """>" & chr(10))
	'		Response.Write("<input type='hidden' name='bestCallTime' value=""" & bestCallTime & """>" & chr(10))
			Response.Write("<input type='hidden' name='faxNum' value=""" & faxNum & """>" & chr(10))
			Response.Write("<input type='hidden' name='howLearnedAbout' value=""" & howLearnedAbout & """>" & chr(10))
			Response.Write("<input type='hidden' name='accountNotes' value=""" & accountNotes & """>" & chr(10))
	
			Response.Write("<noscript><input type='submit' value='Error - return to the form' id='submit1' name='submit1'></noscript>" & chr(10))
			Response.Write("</form></body></html>" & chr(10))
			Response.flush
	end if ' eCode = 0
%>