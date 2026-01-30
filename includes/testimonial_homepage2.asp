<!--#include virtual='/ssi/dbconn.asp'-->
<%
' ADO Constant. Dont change this
	Const adCmdText = &H0001

		' Connection string and SQL statement
	Dim query, connStr
		query = "SELECT  endorsements_shortened.ID, endorsements_shortened.Title, endorsements_shortened.Testimonial, endorsements_shortened.Extra FROM endorsements_shortened"
'		connStr = "Provider=Microsoft.Jet.OLEDB.4.0; Data Source=" & _
'				Server.MapPath("/_private/testimonials.mdb")
		connStr = "Driver=" & sDriver & ";Server=" & sServer & ";Database=" & "testimonials" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"
		' Opening database
	Dim rs
		Set rs_endorsements = Server.CreateObject("ADODB.Recordset")
		rs_endorsements.CursorLocation = 3
		rs_endorsements.Open query, connStr, 3,,adCmdText

		' Generating random number from total number of records
	Dim intRnd
		Randomize Timer
		intRnd = (Int(RND * Cint(rs_endorsements.RecordCount)))
		' Now moving the cursor to random record number
		rs_endorsements.Move intRnd

		' Showing the random statement
		Response.Write "<p id='testimonial_text'>" & rs_endorsements("Testimonial") & "</p><p id='testimonial_text_credit'>" & rs_endorsements("Title") & "</p>"

		' Closing the database
		rs_endorsements.Close
		Set rs_endorsements = Nothing


%>