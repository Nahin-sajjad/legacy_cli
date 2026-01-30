 <%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 2.4 8/6/2007

	Response.Buffer = true
'	if not session("webMasterAccess") then Response.Redirect("login.asp?task=logout")
'	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
	if not session("adminAccess") then Response.Redirect("login.asp")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->


<%
'	+++++	Define page vars
	frameName = "translators"

	set rsDB = Server.CreateObject("ADODB.Recordset")

	task = Request.QueryString("task")
	if task = "remove" then ' remove selected item(s)
		for c = 1 to Request.Form.Count ' Search form for items to delete
			ID = Request.Form.Item(c)
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0 and session("adminAccess") then
'				Only de-activate admin records - 9/12/2006
				rsDB.Open "UPDATE admin.users SET activeRecord=0 WHERE ID=" & ID, adminConn, 0, 1
'				Save adminID with deleted record
				rsDB.Open "UPDATE admin.users SET deletedByAdminID=" & session("adminID") & ",dateUpdated='" & formatDate(date()) & "' WHERE ID=" & ID, adminConn, 0, 1
'				rsDB.Open "DELETE FROM users WHERE ID = " & ID, adminConn, 0, 1 ' cascade delete users and settings table
				delCount = delCount + 1
			end if
		next
		Set rsDB = Nothing
		Response.Redirect( frameName & ".asp?msgCode=4&search=hold&delCount=" & delCount )
	end if ' task = "remove"
	
	ID = Request.QueryString("ID") ' 0 if a new record
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	ID = cLng(ID)
	
	activeRecord = checkNull(Request.Form("activeRecord"),"t/f")
	
	firstName = capFirst(checkNull(Request.Form("firstName"),30))
	lastName = capFirst(checkNull(Request.Form("lastName"),30))
	translatorLanguage = checkNull(Request.Form("translatorLanguage"),"int")
	userName = checkNull(Request.Form("userName"),15)
	password = checkNull(Request.Form("password"),15)
	email = checkNull(parseEmail(Request.Form("email")),50)
	dateAdded = checkNull(Request.Form("dateAdded"),"date")
	if not isDate(dateAdded) then dateAdded = date()
	adminAccess = checkNull(Request.Form("adminAccess"),"t/f")
	webMasterAccess = checkNull(Request.Form("webMasterAccess"),"t/f")
	if webMasterAccess then adminAccess = true

	orginalAdminAccess = adminAccess
	if ID > 0 then ' Check for existing account low/high level access
		rsDB.Open "SELECT users.adminAccess AS orginalAdminAccess FROM users WHERE ID=" & ID, adminConn,0,1
		if not rsDB.EOF and not rsDB.BOF then orginalAdminAccess = checkNull(Request.Form("orginalAdminAccess"),"t/f")
		rsDB.Close
	end if

'	Low level has no access to admin screens
'	High level access may edit all low level, add other high level accesses, and upgrade low level to high level
'	High level access can only edit their own high level account, not others.
'	Webmaster level may edit all accounts
	allowEdit = false
	if session("adminID") = ID then allowEdit = true ' edit own account always
	if session("adminAccess") and not adminAccess then allowEdit = true ' allow an admin to edit all non-admin
	if session("adminAccess") and adminAccess and ID=0 then allowEdit = true ' allow an admin to add a new admin
	if session("adminAccess") and not orginalAdminAccess and ID > 0 then allowEdit = true ' allow an admin to change low to high level
	if session("webMasterAccess") then allowEdit = true ' web Master can edit all
	if not allowEdit then Response.Redirect("login.asp?task=logout")
	
'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = "" ' multiple message system
	
'	Check for existing username / password combo
	badPass = false
	SQL = "SELECT users.ID FROM admin.users WHERE (userName = '" & userName & "') AND (password = '" & password & "')"
	rsDB.Open SQL, adminConn,0,1
	if not rsDB.EOF and not rsDB.BOF then ' username / pass combo found
		if ID = 0 then badPass = true ' new record atempting to use an existing user/pass
		if cStr(ID) <> cStr(rsDB("ID")) then badPass = true ' logged in user trying to use an existing user/pass
	end if
	rsDB.Close
	if badPass then eCode = eCode & "4"
	
	if session("adminAccess") then ' only 1 character required
		if notValid(password,1) then eCode = eCode & "3"
		if notValid(userName,1) then eCode = eCode & "2"
		else
			if notValid(password,6) then eCode = eCode & "3"
			if notValid(userName,6) then eCode = eCode & "2"
	end if
	
	if notValid(firstName,1) then eCode = eCode & "1"

'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++
	
	if eCode = "" then ' no errors
		if ID = 0 then ' create new record and set ID
			newRecord = true
			rsDB.CursorLocation = 3
			rsDB.Open "admin.users", adminConn, 1, 3
			rsDB.Addnew
			fillDefaultValueTinyInt(rsDB)
		
			rsDB("dateAdded") = date()
			rsDB("translatorAccess") = BoolToInt(True)
			rsDB("activeRecord") = 0
			rsDB("adminAccess") = 0
			rsDB("webMasterAccess") = 0
			rsDB.Update
			ID = rsDB("ID") ' new ID #
			rsDB.Close
			
			rsDB.Open "admin.settings", adminConn, 1, 3 ' add default settings
			rsDB.Addnew
			fillDefaultValueTinyInt(rsDB)
			rsDB("ID") = ID
			rsDB("recordsPerPage") = 30			
			rsDB("show9999") = 0			
			rsDB("showGroups") = 0			
			rsDB("showSearch") = 0			
			rsDB("showUnused") = 0			
			rsDB("deleteActive") = 0			
			rsDB("showName") = 0			
			rsDB.Update
			rsDB.Close			
		end if
		
'		Save info to database
		SQL = "SELECT users.* FROM admin.users WHERE ID = " & ID & " and translatorAccess = 1"
		rsDB.Open SQL, adminConn,1,3
		if not rsDB.BOF and not rsDB.EOF then
			rsDB("dateUpdated") = date()
			rsDB("activeRecord") = BoolToInt(activeRecord)
			
			rsDB("firstName") = firstName
			rsDB("lastName") = lastName
			rsDB("translatorLanguage") = translatorLanguage
			rsDB("userName") = userName
			rsDB("password") = password
			rsDB("email") = email
			
			rsDB("adminAccess") = BoolToInt(adminAccess)
			rsDB("webMasterAccess") = BoolToInt(webMasterAccess)
			
			rsDB.Update
		end if
		rsDB.Close
		set rsDB = Nothing
		
		if cStr(ID) = cStr(session("adminID")) then ' an admin has edited their own account
			session("adminFullName") = firstName & " " & lastName
		end if

		if Session("searchField") = "" then
			Session("searchField") = "fullName"
		end if
		Session("searchText") = lastName
		
		if newRecord then Response.Redirect( frameName & ".asp?msgCode=3&search=hold")' new record added
		Response.Redirect( frameName & ".asp?msgCode=2&search=hold")' record updated
		
		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body background='../images/background.gif' topmargin='10' marginheight='10' onLoad='document.forms[0].submit();'>" & chr(10))
			Response.Write("<div align='center'><a href='../index.asp' name='pageTop'><img src='../images/banner_admin.gif' border='0'></a><br><img src='../images/spacer.gif' width='10' height='800'></div>" & chr(10))
			Response.Write("<div align='center'><img src='../images/spacer.gif' width='10' height='10'><br><a href='../index.asp' name='pageTop'><img src='../images/banner_admin.gif' border='0'></a><br><img src='../images/spacer.gif' width='10' height='800'></div>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_edit.asp?ID=" & ID & "&eCode=" & eCode & "' id='form1' name='form1'>" & chr(10))
		'	Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
		'	Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
					
			Response.Write("<input type='hidden' name='firstName' value=""" & firstName & """>" & chr(10))
			Response.Write("<input type='hidden' name='lastName' value=""" & lastName & """>" & chr(10))
			Response.Write("<input type='hidden' name='translatorLanguage' value=""" & translatorLanguage & """>" & chr(10))
			Response.Write("<input type='hidden' name='userName' value=""" & userName & """>" & chr(10))
			Response.Write("<input type='hidden' name='password' value=""" & password & """>" & chr(10))
			Response.Write("<input type='hidden' name='email' value=""" & email & """>" & chr(10))
			Response.Write("<input type='hidden' name='adminAccess' value=""" & adminAccess & """>" & chr(10))
			Response.Write("<input type='hidden' name='webMasterAccess' value=""" & webMasterAccess & """>" & chr(10))
			Response.Write("<noscript><input type='submit' class='submit' value='Validation error - Click here to return to the form' id='submit1' name='submit1'></noscript>" & chr(10))
			Response.Write("</form></body></html>" & chr(10))
			Response.flush
	end if
%>