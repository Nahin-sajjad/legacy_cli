<%
'	Ver 3.0 9/20/2006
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

<!--#include virtual='/ssi/popup_table_info.asp'-->

<%
	tableName = Request.QueryString("tableName")
	catID = Request.QueryString("catID")
	if catID = "" or not isNumeric(catID) then catID=0 else catID = cInt(catID)
	
	set rsDB = Server.CreateObject("ADODB.Recordset")	
	
	categoryName = ""' init. var

'	call setTableInfo ()'../ssi/popup_table_info.asp

	task = Request.QueryString("task")
	if task = "remove" then ' remove selected item(s)
		for c = 1 to Request.Form.Count'  Search form for items to delete
			ID = Request.Form.Item(c)
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0 then
		'		SQL = "DELETE FROM " & tableName & " WHERE " & idField & " = " & ID
				SQL = "UPDATE " & dbName & "." & tableName & " SET activeRecord=0 WHERE " & idField & " = " & ID
				rsDB.Open SQL, dbConn, 0, 1
				delCount = delCount + 1
			end if
		next
		Set rsDB = Nothing
		Response.Redirect("popup_table_display.asp?tableName=" & tableName & "&catID=" & catID & "&msgCode=4&search=hold&delCount=" & delCount )
	end if' task = "remove"
	
	ID = Request.QueryString("ID")
	if ID = "" then Response.Redirect("popup_table_display.asp?tableName=" & tableName & "&catID=" & catID & "&msgCode=1&search=hold")
	
	jobTitle = checkNull(Request.Form("jobTitle"),150)

	for c = 1 to fieldCount' Retrieve fields from _update.asp validation form
		fieldInfo(c,2) = checkNull(Request.Form( fieldInfo(c,0)), fieldInfo(c,4) )
		if isNull(fieldInfo(c,2)) then fieldInfo(c,2) = ""
		fieldInfo(c,2) = replace(fieldInfo(c,2),chr(34),chr(39))' replace " with '
		fieldInfo(c,2) = replace(fieldInfo(c,2),"#","")		
	next
	
	activeRecord = checkNull(Request.Form("activeRecord"),"t/f")
	
'	Validate form
	eCode = 0
	
	for c = fieldCount to 1
		if len(fieldInfo(c,2)) < fieldInfo(c,5) then eCode = c
	next
	
	if eCode = 0 then 'no errors
		if ID = 0 then ' create new record and set ID
			newRecord = true
			rsDB.CursorLocation = 3
			rsDB.Open dbName & "." & tableName, dbConn, 1, 3
			rsDB.Addnew
			fillDefaultValueTinyInt(rsDB)		
			rsDB("dateAdded") = date()
			rsDB("activeRecord") = 0
			rsDB.Update
			ID = rsDB( idField ) ' new ID #
			rsDB.Close
		end if
		
'		Save info to database
		rsDB.Open "SELECT " & tableName & ".* FROM " & dbName & "." & tableName & " WHERE " & idField & "=" & ID, dbConn, 1,3
		if not rsDB.BOF and not rsDB.EOF then
			for c = 1 to fieldCount
				rsDB( fieldInfo(c,0) ) = fieldInfo(c,2)
				if tableName = "subCategory" then rsDB("catID") = catID
			next
			
			rsDB("activeRecord") = BoolToInt(activeRecord)
			rsDB("dateUpdated") = date()
			
			rsDB.Update
		end if
		rsDB.Close
		set rsDB = Nothing

		if newRecord then Response.Redirect("popup_table_display.asp?tableName=" & tableName & "&catID=" & catID & "&msgCode=3&search=hold&ID=" & ID )' new record added
		Response.Redirect("popup_table_display.asp?tableName=" & tableName & "&catID=" & catID & "&msgCode=2&search=hold&ID=" & ID )' record updated

		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body bgcolor='#ffffff' background='../images/background.gif' onLoad='document.forms[0].submit();'>" & chr(10))
			Response.Write("<form method='post' action='popup_table_edit.asp?tableName=" & tableName & "&ID=" & ID & "&eCode=" & eCode & "' id='form1' name='form1'>" & chr(10))
			for c = 1 to fieldCount
				Response.Write("<input type='hidden' name='" & fieldInfo(c,0) & "' value=""" & fieldInfo(c,2) & """>" & chr(10))
			next
			
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
			
			Response.Write("<noscript><input type='submit' class='submit' value='Validation error - Click here to return to the form' id='submit1' name='submit1'></noscript>" & chr(10))
			Response.Write("</form></body></html>" & chr(10))
			Response.flush
	end if
%>