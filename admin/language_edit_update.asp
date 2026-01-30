<%
	Response.Buffer = true
	if session("translatorAccess") then
	  'allow language consultants access to page
	 else
		'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
		if not session("passAccess") then Response.Redirect("/admin/login.asp?task=logout")
	end if
codePage = 65001
response.charset = "utf-8"
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/asi_record_display.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<%	
'	+++++	Define page vars
	
update_submit = Request.Form("update_submit")
translationSource = Request.Form("formTextToTranslate")
submittedTranslation = Request.Form("submittedTranslation")
translatorNum = Request.Form("translatorNum")
translatorName = Request.Form("translatorNum")
translatorNotes = Request.Form("submittedTranslatorNotes")
page_id = Request.Form("page_id")
section_code = Request.Form("section_code")
langID = Request.Form("langID")
langName = Request.Form("langName")
activeID = Request.Form("activeID")
translatorID = Request.Form("translatorID")
caseID = Request.Form("caseID")

msgCode = 0 'no errors
if not (submittedTranslation = "") then	
	if (translatorNum = "1") then 'this block of text was submitted by the first translator, from english to foreign language
	'	Update the translationsActive record 
		Set rsDB= Server.CreateObject("ADODB.Recordset")
		strSQL1 = "SELECT * FROM translationsactive WHERE ID=" & activeID & " "
		rsDB.Open strSQL1,languageConn,1,3
		
		' let's verify if translator one has already submitted (page could be stale)
		if isNull(rsDB("translator1ID")) then ' translator 1 has been verified, ok to proceed
		
			rsDB("translator1ID") = translatorID
			rsDB("translator1Notes") = translatorNotes	
			rsDB("foreign") = submittedTranslation	
			
			rsDB.Update
	
			translator1ID = rsDB("translator1ID")
			translator2ID = rsDB("translator2ID")
			translator1Notes = rsDB("translator1Notes")
			translator2Notes = rsDB("translator2Notes")
			english1 = rsDB("english1")
			foreign = rsDB("foreign")
			english2 = rsDB("english2")
			
			' Make an archived copy of this record to translationsLog table
			Set rsDB1 = Server.CreateObject("ADODB.Recordset")	
			rsDB1.Open "translationslog", LanguageConn, 1, 3 
			rsDB1.Addnew
			rsDB1("sectionCode") = section_code	
			rsDB1("lang_id") = langID	
			rsDB1("translator1ID") = translator1ID	
			rsDB1("translator1Notes") = translatorNotes	
			rsDB1("english1") = translationSource	
			rsDB1("foreign") = submittedTranslation	
			rsDB1("caseID") = caseID	
			rsDB1.Update
			rsDB1.Close
			set rsDB1= Nothing
	
			rsDB.Close
			set rsDB= Nothing
	
			msgCode = 2
		else
			msgCode = 5 'section has already been submitted by previous translator
		end if 'translator 1 verification
	end if
	
	if (translatorNum = "2") then
	
	'	Update the translationsActive record 
		Set rsDB= Server.CreateObject("ADODB.Recordset")
		strSQL1 = "SELECT * FROM translationsActive WHERE ID=" & activeID & " "
		rsDB.CursorLocation = 3
		rsDB.Open strSQL1,languageConn,1,3
			
		' let's verify if translator this is really translator 2 (page could be stale)
		if isNull(rsDB("translator1ID")) then ' translator 2 has been unverified, do not proceed
			msgCode = 5 'section has already been submitted by previous translator
		else 'translator 2 has been verified, ok to proceed
			rsDB("translator2ID") = translatorID
			rsDB("translator2Notes") = translatorNotes
			rsDB("english2") = submittedTranslation	
			
			rsDB.Update
		
			translator1ID = rsDB("translator1ID")
			translator2ID = rsDB("translator2ID")
			translator1Notes = rsDB("translator1Notes")
			translator2Notes = rsDB("translator2Notes")
			english1 = rsDB("english1")
			foreign = rsDB("foreign")
			english2 = rsDB("english2")
			caseID = rsDB("caseID")
		
			
			' If the retranslation back to english matches original source english, we will commit the new translation to the 
			' foreign_table.  The records from translationsActive is deleted.
			if rsDB("english1") = rsDB("english2") then ' retranslation match confirmed, english matches original source english
				Set rsDB4= Server.CreateObject("ADODB.Recordset")
				strSQL2 = "SELECT * FROM foreign_text WHERE page_id = " & page_id & " AND section_code='" & section_code & "' "
				rsDB4.Open strSQL2,languageConn,1,3
				
				' update foreign_table text with the new translation
				Do While not rsDB4.EOF  
					rsDB4("lang_" & LCase(langName)) = foreign	
					rsDB4("eng_" & LCase(langName)) = english1
					rsDB4.Update
					rsDB4.MoveNext
				Loop
				rsDB4.Close
				set rsDB1= Nothing
		
				
				' delete record from translationsActive table
				Set rsDB2= Server.CreateObject("ADODB.Recordset")
				rsDB2.Open "DELETE FROM translationsActive WHERE ID = " & activeID & " ",languageConn,1,3
				set rsDB2= Nothing
	
			msgCode = 3 'retranslation matches, text has been updated
			' Update the archived copy of this record in translationsLog
			Set rsDB1 = Server.CreateObject("ADODB.Recordset")	
			strSQL1 = "SELECT * FROM translationslog WHERE caseID=" & caseID & " "
			rsDB1.Open "translationslog", LanguageConn, 1, 3 
			Do While not rsDB1.EOF   
			if isNull(rsDB1("translator2ID")) then
				rsDB1("translator2ID") = translatorID	
				rsDB1("translator2Notes") = translatorNotes	
				rsDB1("english2") = submittedTranslation	
				rsDB1("final") = 1
				rsDB1.Update
			end if
			rsDB1.MoveNext
			Loop
			rsDB1.Close
			set rsDB1= Nothing
			
			' delete all records from translationsLog table except final
			Set rsDB3= Server.CreateObject("ADODB.Recordset")
			rsDB3.Open "DELETE FROM translationslog WHERE caseID = '" & caseID & "' and final <> 1 ",languageConn,1,3
	'		set rsDB3= Nothing
			
			
			else 	' Retranslation does not match.  The same record is kept; however the translation attempts and translator IDs are removed.
		
				rsDB("translator1ID") = Null	
				rsDB("translator1Notes") = Null	
				rsDB("translator2ID") = Null	
				rsDB("translator2Notes") = Null	
				rsDB("foreign") = Null	
				rsDB("english2") = Null	
				rsDB.Update
	
				' Update the archived copy of this record in translationsLog
				Set rsDB1 = Server.CreateObject("ADODB.Recordset")	
				strSQL1 = "SELECT * FROM translationslog WHERE caseID=" & caseID & " "
				rsDB1.Open "translationslog", LanguageConn, 1, 3 
				Do While not rsDB1.EOF   
				if isNull(rsDB1("translator2ID")) then
					rsDB1("translator2ID") = translatorID	
					rsDB1("translator2Notes") = translatorNotes	
					rsDB1("english2") = submittedTranslation
					rsDB1.Update				
				end if
				rsDB1.MoveNext
				Loop
				rsDB1.Close
				set rsDB1= Nothing
	
	
				msgCode = 4 'retranslation failed
					
			end if
		
		rsDB.Close
		set rsDB= Nothing
	end if
	end if
else
	msgCode = 1 'translation field empty
end if

Response.Redirect("language_edit.asp?language=" & langName & "&page_id=" & page_id & "&msgCode=" & msgCode)
%>