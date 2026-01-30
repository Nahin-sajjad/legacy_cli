<%

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("/admin/login.asp?task=logout")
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
	foreign_language_text = Request.Form("foreign_text")
	current_english = Request.Form("current_english")
	page_id = Request.Form("page_id")
	section_code = Request.Form("section_code")
	lang_code = Request.Form("lang_code")

response.Write("update_submit: " & update_submit &"<br>")
response.Write("foreign_language_text: " & foreign_language_text &"<br>")
response.Write("current_english: " & current_english &"<br>")
response.Write("page_id: " & page_id &"<br>")
response.Write("section_code: " & section_code &"<br>")
response.Write("lang_code: " & lang_code &"<br>")
	
	if update_submit <> 1 then Response.Redirect("language_edit.asp?msgCode=1")


'		Update the account record 
		
		Set rs_language= Server.CreateObject("ADODB.Recordset")
		strSQL1 = "SELECT section_code,lang_" & lang_code & ",eng_" & lang_code & " FROM foreign_text WHERE section_code='" & section_code & "'"
		rs_language.Open strSQL1,languageConn,1,3
			
		rs_language("lang_"&lang_code) = foreign_language_text
		rs_language("eng_"&lang_code) = current_english

		
		rs_language.Update
		rs_language.Close
		
		
		set rs_language = Nothing
		
		Response.Redirect("language_edit.asp?language=" & lang_code & "&page_id=" & page_id & "&msgCode=0")

%>