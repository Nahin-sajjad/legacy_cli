<%
Response.Buffer = true
codePage = 65001
response.charset = "utf-8"
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/asi_record_display.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<%	
			
			' If the retranslation back to english matches original source english, we will commit the new translation to the 
			' foreign_table.  The records from translationsActive is deleted.
				Set rsDB4= Server.CreateObject("ADODB.Recordset")
				strSQL2 = "SELECT * FROM foreign_text WHERE page_id = '21' AND section_code = 'llogin_01a'"
				rsDB4.Open strSQL2,languageConn,1,3
				
				' update foreign_table text with the new translation
				Do While not rsDB4.EOF  
					rsDB4("lang_chinese") = "11111111111"	
					rsDB4("eng_chinese") = "22222222222"
					rsDB4.Update
					rsDB4.MoveNext
				Loop
				rsDB4.Close
				set rsDB1= Nothing
		
				
%>