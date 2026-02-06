<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 3.1  8/8/2007

	Response.Buffer = true
	if not session("adminAccess") then Response.Redirect("../admin/login.asp?task=logout")
'	if not session("passAccess") then Response.Redirect("../admin/login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	frameName = "documents"

	set rsDB = Server.CreateObject("ADODB.RecordSet")

	if Request.QueryString("task") = "remove" then ' remove selected item(s)
		for c = 1 to Request.Form.Count ' Search form for items to delete
			ID = Request.Form.Item(c)
	'		Response.Write("<br>ID=" & ID )
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0 then
				docFileName = ""
				rsDB.Open "SELECT documents.docFileName FROM documents WHERE ID=" & ID, recordsConn, 0, 1
				docFileName = rsDB("docFileName")
				rsDB.Close
				set fs = CreateObject("Scripting.FileSystemObject")
				if fs.FileExists(server.MapPath("/" & application("documentsFolder")) & "/" & docFileName) then fs.DeleteFile (server.MapPath("/" & application("documentsFolder")) & "/" & docFileName)
				set fs = nothing
				
'				delete record
				rsDB.Open "DELETE FROM documents WHERE ID=" & ID, recordsConn, 0, 1
				delCount = delCount + 1
			end if
		next
		Set rsDB = Nothing
		Response.Redirect( frameName & ".asp?msgCode=4&search=hold&delCount=" & delCount )
	end if ' task = "remove"

	ID = Request.QueryString("ID") ' 0 if a new record
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	
'	+++++++		SoftArtisans FTP SA-Fileup component must be installed on the server
	set upl = server.CreateObject("SoftArtisans.FileUp")
	
	dateAdded = checkNull(upl.Form("dateAdded"),"date")
	activeRecord = checkNull(upl.Form("activeRecord"),"t/f")
	
	docTypeID = checkNull(upl.Form("docTypeID"),"num")
	docName = checkNull(upl.Form("docName"),50)
	docDesc = checkNull(upl.Form("docDesc"),"memo")
	docFileName = checkNull(upl.Form("docFileName"),50)' hidden field
	featuredRecord = checkNull(upl.Form("featuredRecord"),"t/f")
	
	acceptTypes = upl.Form("acceptTypes")' hidden field
	
	tmpFileName = upl.Form("fileName")' .tmp file name: Upl creates a .tmp loc. on the users machine
	userFileName = lcase(upl.userFileName)' upl code: Get actual text entered in form field
				
	set fs = CreateObject("Scripting.FileSystemObject")
	fileDeleted = false
	uploadSuccess = false
	
'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = ""
	
	if len(docDesc) > 250 then
		eCode = eCode & "7" ' text too long
		eCodeInfo = len(docDesc)
	end if
	
'	docName length checked with jScript validation on documents_edit.asp page
'	docFileName length checked with jScript validation on documents_edit.asp page

'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++
	
	if userFileName <> "" and inStr(userFileName,".") > 1 then ' 'Browse' used and new file entered ( new or replace)
'		+++++++		Parse file name for legal characters only
'		Response.Write("<br>userFileName=" & userFileName)
		fileName = mid(userFileName, inStrRev(userFileName, "\") + 1) ' remove path
		fileName = left(fileName, inStrRev(fileName, ".") - 1 ) ' remove extension
			
		fileExt = mid(userFileName, inStrRev(userFileName, ".") + 1) ' get file extension
		parsedFileName = ""
			
		for c = 1 to len(fileName)' parse all but letters and numbers out
			charCode = mid(fileName,c,1)
			if not isNull(charCode) and charCode <> "" then
				charCode = asc(charCode)' keep only numbers and letters
				if charCode < 48 then charCode = 95 ' _
				if charCode > 58 and charCode < 65 then charCode = 95
				if charCode > 90 and charCode < 97 then charCode = 95
				if charCode > 122 then charCode = 95
				else
					charCode = 95
			end if
			parsedFileName = parsedFileName & chr(charCode)
		next
		
		parsedFileName = replace(parsedFileName,"___","_")
		parsedFileName = replace(parsedFileName,"__","_")

		fileName = parsedFileName & "." & fileExt' fileName now parsed
		
'		+++++++		fileName parsed and fileExt created
		
		if inStr(acceptTypes,fileExt) then ' acceptable file type, upload

			serverFileName = server.MapPath("/" & application("documentsFolder")) & "/" & fileName ' path and name on server
'			Response.Write("<br>serverFileName=" & serverFileName)
'			Response.Write("<br>tmpFileName=" & tmpFileName)
			if fs.FileExists(serverFileName) and docFileName <> fileName then eCode = eCode & "6" ' error, replacement doc being uploaded

			upl.Path = tmpFileName ' upload the file to the server : location on users computer - .tmp name

'			if upl.TotalBytes > 100000 then eCode = eCode & "2" ' error, file size too large - cannot reformat				
			if upl.IsEmpty then eCode = eCode & "3" ' error, file that you uploaded was empty
			if upl.ContentDisposition <> "form-data" then eCode = eCode & "4" ' error, browser does not support

			if eCode = "" then				
				on error resume next
				upl.SaveAs serverFileName ' --- this uses upl.Path property - must be set
				if Err <> 0 then eCode = eCode & "5" ' error, file permissions not set?
			end if
			
			else ' error, unacceptable file type
				eCode = "1"
		end if
			
		if eCode = "" then ' no errors
			uploadSuccess = true ' file upload successful
	'		++++++++ if replacement file uploaded, check for and delete original file
			if docFileName <> "" then ' original name
				docDeleted = true
				fileDeleted = true
				if docFileName <> fileName then ' different file name used, remove original
					filePath = server.MapPath("/" & application("documentsFolder")) & "/" & docFileName
	'				Response.Write("<br>filePath=" & filePath)
					if fs.FileExists(filePath) then 
						fs.DeleteFile(filePath)'  Remove file from server
					end if
				end if
			end if
		end if ' eCode <> ""
		
		else ' userFileName = "" or inStr(userFileName,".") = 0
			if not isNull(docFileName) then
				if inStr(docFileName,".") = 0 then eCode = "1" ' error, missing file type unacceptable
			end if
	end if ' userFileName <> ""
	
	set fs = nothing
	set upl = nothing
	
'	Save documents info to the database
	if eCode = "" then ' no errors
		if ID = 0 then ' create new record and set ID
			newRecord = true
			rsDB.CursorLocation = 3
			rsDB.Open "documents", recordsConn, 1, 3 ' create new record
			rsDB.Addnew
			rsDB("dateAdded") = date()
			rsDB.Update
			ID = rsDB("ID")
			rsDB.Close
		end if

'		Update the record 
		rsDB.Open "SELECT documents.* FROM documents WHERE documents.ID = " & ID, recordsConn, 1, 3
		if not rsDB.BOF and not rsDB.EOF then
			rsDB("dateUpdated") = date()
			rsDB("activeRecord") = activeRecord
			rsDB("docTypeID") = docTypeID
			rsDB("docName") = docName
			rsDB("docDesc") = checkNull(docDesc,250)
			rsDB("featuredRecord") = featuredRecord
			if uploadSuccess then rsDB("docFileName") = fileName
	
			rsDB.Update
		end if
		rsDB.Close
		Set rsDB = Nothing
		
		if Session("searchField") = "" or isNull(Session("searchField")) then
			Session("searchField") = "docName"
			Session("searchText") = docName
		end if
	
		if newRecord then
			if uploadSuccess then
				Response.Redirect( frameName & ".asp?msgCode=5&search=hold&docTypeID=" & docTypeID) ' new record added - file uploaded
				else
					Response.Redirect( frameName & ".asp?msgCode=3&search=hold&docTypeID=" & docTypeID) ' new record added
			end if
		end if
		
		if fileDeleted then 
			Response.Redirect( frameName & ".asp?msgCode=6&search=hold") ' record updated - new file added
			else
				Response.Redirect( frameName & ".asp?msgCode=2&search=hold") ' record updated
		end if

		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body onLoad='document.forms[0].submit();' bgcolor='#ffffff'>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_edit.asp?ID=" & ID & "&eCode=" & eCode & "' id=form1 name=form1>" & chr(10))
			Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='docTypeID' value=""" & docTypeID & """>" & chr(10))
			Response.Write("<input type='hidden' name='docName' value=""" & docName & """>" & chr(10))
			Response.Write("<input type='hidden' name='docDesc' value=""" & docDesc & """>" & chr(10))
			Response.Write("<input type='hidden' name='docFileName' value=""" & docFileName & """>" & chr(10))
			Response.Write("<input type='hidden' name='featuredRecord' value=""" & featuredRecord & """>" & chr(10))
			Response.Write("<noscript><input type='submit' value='Error - return to the form' id='submit1' name='submit1'></form></body></html>" & chr(10))
			Response.flush
	end if ' eCode = 0
%>
	