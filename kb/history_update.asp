<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("../login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	frameName = "history"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")

	if Request.QueryString("task") = "remove" then ' remove selected item(s)
		for c = 1 to Request.Form.Count'  Search form for items to delete
			ID = Request.Form.Item(c)
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0 then
'				Only de-activate records
				rsDB.Open "UPDATE history SET activeRecord=false WHERE ID=" & ID, logConn, 0, 1
'				rsDB.Open "DELETE FROM history WHERE ID = " & ID, logConn, 0, 1
				delCount = delCount + 1
			end if
		next
		Set rsDB = Nothing
		Response.Redirect( frameName & ".asp?msgCode=4&search=hold&delCount=" & delCount )
	end if' task = "remove"	
	
	ID = Request.QueryString("ID") ' 0 if a new record
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	
	function parseQuote(textBody)
		if not isNull(textBody) then
			parseQuote = replace(textBody,chr(34),"'")
		end if
	end function

	dateAdded =  checkNull(Request.Form("dateAdded"),"date")
'	activeRecord = checkNull(Request.Form("activeRecord"),"0/1")
	activeRecord = Request.Form("activeRecord")
	
	author =  checkNull(parseQuote(capFirst(Request.Form("author"))),50)
	title =  checkNull(parseQuote(Request.Form("title")),150)
'	abstract =  checkNull(parseQuote(Request.Form("abstract")),"memo")
	body =  checkNull(parseQuote(request.Form("body")),"memo")
'	footer =  checkNull(parseQuote(Request.Form("footer")),"memo")
	
'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = ""
	
'	if len(body) > 250 then
'		eCode = eCode & "4" ' text too long
'		eCodeInfo = len(body)
'	end if
	
	if notValid(body,10) then eCode = eCode & "3" end if
	if notValid(title,2) then eCode = eCode & "2" end if
	if notValid(author,2) then eCode = eCode & "1" end if

'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++
	
	if eCode = "" then ' no errors
		if ID = 0 then ' create new record and set ID
			newRecord = true
			rsDB.CursorLocation = 3
			rsDB.Open "log.history", logConn, 1, 3,0
			rsDB.AddNew
			rsDB("dateAdded") = date()
			rsDB("activeRecord") = 0
			rsDB.Update
			ID = rsDB("ID")
			rsDB.Close
		end if

'		Save info to database
		rsDB.Open "SELECT history.* FROM log.history WHERE ID = " & ID, logConn, 1, 3
		if not rsDB.BOF and not rsDB.EOF then
			rsDB("dateUpdated") = date()
			rsDB("activeRecord") = 1
			
			rsDB("author") = author
			rsDB("title") = title
	'		rsDB("abstract") = abstract
			rsDB("body") = body
	'		rsDB("footer") = footer
	
			rsDB.Update
		end if
		rsDB.Close
		Set rsDB = Nothing

		if newRecord then Response.Redirect( frameName & ".asp?msgCode=3&search=hold")' new record added
		Response.Redirect( frameName & ".asp?msgCode=2&search=hold")' record updated

		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body onLoad='document.forms[0].submit()'>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_edit.asp?ID=" & ID & "&eCode=" & eCode & "' id=form1 name=form1>" & chr(10))
			Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
				
			Response.Write("<input type='hidden' name='author' value=""" & author & """>" & chr(10))
			Response.Write("<input type='hidden' name='title' value=""" & title & """>" & chr(10))
	'		Response.Write("<input type='hidden' name='abstract' value=""" & abstract & """>" & chr(10))
			Response.Write("<input type='hidden' name='body' value=""" & body & """>" & chr(10))
	'		Response.Write("<input type='hidden' name='footer' value=""" & footer & """>" & chr(10))
			
			Response.Write("<noscript><input type='submit' class='submit' value='Validation error - Click here to return to the form' id='submit1' name='submit1'></noscript>" & chr(10))
			Response.Write("</form></body></html>" & chr(10))
			Response.flush
	end if
%>